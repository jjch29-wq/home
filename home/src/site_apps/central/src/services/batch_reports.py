"""Read-only batch inputs, one workbook build per report, independent file results."""
from contextlib import nullcontext
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryDirectory
from zipfile import is_zipfile

from site_apps.central.src.services.report_output import (
    convert_pdf as _default_convert_pdf,
    error_detail,
    pdf_session,
)

convert_pdf = _default_convert_pdf


REPORTS = {
    'month': '월간진도보고서', 'cumulative': '전체누적보고서',
    'daily': '작업감독일보', 'ndt': 'NDT 누계대장',
    'weekly': '주간업무보고서', 'claim': '기성청구내역서',
}

DAILY_SCOPES = {
    'month': '조회 월 저장일별 한 파일',
    'cumulative': '첫 기록부터 조회 월 말까지 (일자별 + 통합 PDF)',
}


@dataclass(frozen=True)
class Job:
    key: str
    name: str
    formats: tuple
    days: tuple = ()
    merged: bool = False


def plan(month, history, formats, *, daily_scope='month'):
    if daily_scope not in DAILY_SCOPES:
        raise ValueError(f'지원하지 않는 작업감독일보 출력 범위입니다: {daily_scope}')
    selected = []
    for day, record in sorted(history.items()):
        if day[:7] <= month and record and len(day) == 10 and date.fromisoformat(day).isoformat() == day:
            selected.append(day)
    current = [day for day in selected if day.startswith(month + '-')]
    daily_days = selected if daily_scope == 'cumulative' else current
    weeks = set()
    for day in current:
        value = date.fromisoformat(day)
        weeks.add(value - timedelta(days=value.weekday()))
    for key, title in REPORTS.items():
        extensions = tuple(formats.get(key, ()))
        if not extensions:
            continue
        name = title + '_' + month.replace('-', '')
        if key == 'daily':
            if not daily_days:
                continue
            for day in daily_days:
                yield Job(key, title + '_' + day.replace('-', ''), extensions, (day,))
            if daily_scope == 'cumulative' and 'pdf' in extensions:
                span = f"{daily_days[0].replace('-', '')}_{daily_days[-1].replace('-', '')}"
                yield Job(key, f'{title}_통합_{span}', ('pdf',), tuple(daily_days), merged=True)
        elif key == 'weekly' and weeks:
            for monday in sorted(weeks):
                start = max(monday, date.fromisoformat(month + '-01'))
                end = monday + timedelta(days=6)
                end = min(end, (start.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1))
                yield Job(key, f'{title}_{start:%Y%m%d}_{end:%Y%m%d}', extensions,
                          (start.isoformat(), end.isoformat()))
        else:
            yield Job(key, name, extensions, tuple(selected if key in ('ndt', 'cumulative') else current))


def new_folder(base, month):
    name = f'{month[:4]}년 {month[5:]}월 보고서'
    for n in range(1, 10000):
        folder = Path(base) / (name if n == 1 else f'{name} ({n})')
        try:
            folder.mkdir()
            return folder
        except FileExistsError:
            continue
    raise FileExistsError('저장할 새 폴더 이름을 만들 수 없습니다.')


def build(job, output, options, history, notify, confirm):
    if not job.days:
        raise ValueError('해당 기간에 저장된 작업일보가 없습니다.')
    if job.key in ('month', 'cumulative'):
        from site_apps.central.src.services.monthly_report_manager import MonthlyReportManager
        result = MonthlyReportManager(options['template']).generate_report(
            options['history_path'], options['month'], str(output), doc_num=options['doc'],
            create_date=options['created'], owner_report_path=options['owner'] or None,
            report_scope=job.key, progress=notify, confirm_checks=confirm,
            cross_checks=options['cross_checks'])
        if not result:
            raise ValueError('보고서에 포함할 작업일보가 없습니다.')
    elif job.key == 'daily':
        from site_apps.central.src.daily_work_log_exporter import DailyWorkLogExporter
        day = job.days[0]
        DailyWorkLogExporter().generate_excel(dict(history[day], date=day), str(output))
    elif job.key == 'ndt':
        from site_apps.central.src.ndt_summary_exporter import NDTSummaryExporter
        NDTSummaryExporter({d: history[d] for d in job.days}).generate(str(output))
    elif job.key == 'weekly':
        from site_apps.central.src.services.excel_exporter import build_weekly_workbook
        start, end = job.days
        cumulative = {d: v for d, v in history.items() if v and d <= end and len(d) == 10}
        week = {d: v for d, v in cumulative.items() if start <= d}
        book = build_weekly_workbook(week, cumulative, options['project'], start, end, '')
        book.save(output)
    elif job.key == 'claim':
        from site_apps.central.src.section_line_billing_dialog import SectionLineBillingDialog
        SectionLineBillingDialog._write_workbook(str(output), options['claim'], notify)


def copy_new(source, target):
    with source.open('rb') as reader:
        writer = target.open('xb')
        try:
            with writer:
                copyfileobj(reader, writer)
        except Exception:
            target.unlink(missing_ok=True)
            raise


def _stamp_binder_page_numbers(doc):
    import fitz

    total_pages = doc.page_count
    for idx, page in enumerate(doc, start=1):
        label = f'Page {idx} of {total_pages}'
        right_edge = page.rect.width - 21.6
        baseline_y = 28.0
        font_size = 9.0
        matched_rects = []
        for block in page.get_text('dict').get('blocks', ()):
            if block.get('type') != 0:
                continue
            for line in block.get('lines', ()):
                bbox = line.get('bbox', (0, 0, 0, 0))
                spans = line.get('spans', ())
                text = ''.join(sp.get('text', '') for sp in spans).strip()
                if bbox[1] < 65 and bbox[0] > page.rect.width * 0.55 and text.startswith('Page '):
                    matched_rects.append(fitz.Rect(bbox))
                    right_edge = bbox[2]
                    if spans:
                        font_size = float(spans[0].get('size') or font_size)
                        origin = spans[0].get('origin')
                        if origin and len(origin) >= 2:
                            baseline_y = float(origin[1])
        if matched_rects:
            for rect in matched_rects:
                page.add_redact_annot(rect + (-2, -2, 2, 2), fill=(1, 1, 1))
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
        text_width = fitz.get_text_length(label, fontname='helv', fontsize=font_size)
        page.insert_text(
            (max(page.rect.width * 0.55, right_edge - text_width), baseline_y),
            label,
            fontsize=font_size,
            fontname='helv',
            color=(0, 0, 0),
        )


def merge_daily_pdfs(items, output):
    import fitz

    if not items:
        raise ValueError('병합할 작업감독일보 PDF가 없습니다.')
    merged = fitz.open()
    try:
        toc = []
        current_month = None
        for day, pdf_path in items:
            start_page = merged.page_count + 1
            ym = day[:7]
            if ym != current_month:
                current_month = ym
                toc.append([1, f'{day[:4]}년 {day[5:7]}월', start_page])
            toc.append([2, day, start_page])
            with fitz.open(str(pdf_path)) as source_doc:
                if source_doc.page_count < 1:
                    raise ValueError(f'{Path(pdf_path).name} 페이지가 비어 있습니다.')
                merged.insert_pdf(source_doc)
        _stamp_binder_page_numbers(merged)
        merged.set_toc(toc)
        merged.save(str(output), garbage=3, deflate=True)
    finally:
        merged.close()


def run_batch(folder, jobs, writer, notify, finished):
    session_ctx = pdf_session() if convert_pdf is _default_convert_pdf else nullcontext(convert_pdf)
    with session_ctx as to_pdf:
        for job in jobs:
            index = list(REPORTS).index(job.key) + 1
            sub = folder / f'{index:02}. {REPORTS[job.key]}'
            if job.merged:
                path = sub / (job.name + '.pdf')
                stage = '통합 PDF 병합'
                problem = ''
                try:
                    notify(job.name + ' · ' + stage)
                    sub.mkdir(exist_ok=True)
                    title = REPORTS[job.key]
                    items = [(day, sub / f"{title}_{day.replace('-', '')}.pdf") for day in job.days]
                    missing = [day for day, pdf_path in items if not pdf_path.is_file()]
                    if missing:
                        preview = ', '.join(missing[:5]) + (' 외' if len(missing) > 5 else '')
                        raise ValueError(f'개별 일보 PDF 누락({preview})으로 통합 PDF를 만들 수 없습니다.')
                    with TemporaryDirectory(dir=folder, prefix='.pmi-', ignore_cleanup_errors=True) as tmp:
                        merged_pdf = Path(tmp) / 'merged.pdf'
                        merge_daily_pdfs(items, merged_pdf)
                        with merged_pdf.open('rb') as stream:
                            if stream.read(5) != b'%PDF-':
                                raise ValueError('통합 PDF 병합 결과를 확인할 수 없습니다.')
                        stage = '파일 저장'
                        copy_new(merged_pdf, path)
                except Exception as exc:
                    problem = error_detail(exc, stage, path)
                finished(job, path, problem)
                continue

            pending = list(job.formats)
            try:
                notify(job.name + ' · 엑셀 작성')
                sub.mkdir(exist_ok=True)
                with TemporaryDirectory(dir=folder, prefix='.pmi-', ignore_cleanup_errors=True) as tmp:
                    workbook = Path(tmp) / 'report.xlsx'
                    writer(job, workbook, lambda stage: notify(f'{job.name} · {stage}'))
                    if not is_zipfile(workbook):
                        raise ValueError('엑셀 파일을 확인할 수 없습니다.')
                    for ext in job.formats:
                        path = sub / (job.name + '.' + ext)
                        stage = '파일 저장'
                        problem = ''
                        try:
                            source = workbook
                            if ext == 'pdf':
                                stage = 'PDF 변환'
                                notify(job.name + ' · ' + stage)
                                source = Path(tmp) / 'report.pdf'
                                to_pdf(workbook, source)
                                with source.open('rb') as stream:
                                    if stream.read(5) != b'%PDF-':
                                        raise ValueError('PDF 변환 결과를 확인할 수 없습니다.')
                                stage = '파일 저장'
                            copy_new(source, path)
                        except Exception as exc:
                            problem = error_detail(exc, stage, path)
                        pending.remove(ext)
                        finished(job, path, problem)
            except Exception as exc:
                for ext in pending:
                    path = sub / (job.name + '.' + ext)
                    finished(job, path, error_detail(exc, '보고서 작성', path))
