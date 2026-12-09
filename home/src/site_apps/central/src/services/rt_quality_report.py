"""Central branch C 401-1 daily RT quality record."""
from collections import defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from site_apps.central.src.services.report_inspection import inspection_method_shift, inspector_name
from site_apps.central.src.services.report_materials import numeric


TITLE = '기술용역 품질불량 기록표'
ROWS_PER_PAGE = 14
FIRST_DATA_ROW = 6
FOOTER_ROW = FIRST_DATA_ROW + ROWS_PER_PAGE
CAUSES = ('센터미스', '농도', '마킹미스', '필름마크', '취급부주의',
          '고객불만', '코드적용 부적합', '기타')


def _text(value):
    return '' if pd.isna(value) else str(value).strip()


def collect_rt_quality(records, site, start, end):
    """Filter by site and date. Split material rows share the same save timestamp."""
    operations = {}
    for position, record in enumerate(records.to_dict('records')):
        if _text(record.get('Site', record.get('현장'))).casefold() != site.strip().casefold():
            continue
        timestamp = pd.to_datetime(record.get('Date', record.get('날짜')), errors='coerce')
        if pd.isna(timestamp):
            continue
        day = timestamp.date()
        if not start <= day <= end or inspection_method_shift(record)[0] != 'RT':
            continue

        kind = _text(record.get('검사구분')).upper()
        original = 0 if kind == 'REP' else (
            numeric(record.get('원본매수')) or numeric(record.get('Usage', record.get('검사량'))))
        explicit_retake = record.get('RTK_재검사')
        retest = numeric(explicit_retake if _text(explicit_retake) else record.get('재검사매수'))
        causes = [numeric(record.get(f'RTK_{cause}')) or numeric(record.get(cause)) for cause in CAUSES]
        counts = [original, retest, *causes]
        if not any(counts):
            continue

        saved = _text(record.get('EntryTime'))
        key = (day, saved or position, kind, *(_text(record.get(field)) for field in
               ('MaterialID', '검사품명', '적용코드', '성적서번호', '관경(Inch)', '조인트수', '작업형태')))
        details = (
            _text(record.get('검사품명')), _text(record.get('업체명')), _text(record.get('적용코드')),
            ', '.join(dict.fromkeys(name for i in range(1, 11)
                                    if (name := inspector_name(record.get('User' if i == 1 else f'User{i}'))))),
        )
        previous, notes = operations.setdefault(key, ([0.0] * len(counts), [set() for _ in details]))
        for i, count in enumerate(counts):
            previous[i] = max(previous[i], count)
        for names, detail in zip(notes, details):
            if detail:
                names.add(detail)

    days = defaultdict(lambda: ([0.0] * (2 + len(CAUSES)), [set() for _ in range(4)]))
    for (day, *_), (counts, notes) in operations.items():
        daily_counts, daily_notes = days[day]
        for i, count in enumerate(counts):
            daily_counts[i] += count
        for target, source in zip(daily_notes, notes):
            target.update(source)
    return [(day, counts, notes) for day, (counts, notes) in sorted(days.items())]


def build_rt_quality_workbook(days):
    """Put fourteen date rows on each A4 sheet, including the form footer."""
    book = Workbook()
    thin = Side(style='thin', color='FF000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for start in range(0, max(1, len(days)), ROWS_PER_PAGE):
        sheet = book.active if start == 0 else book.create_sheet()
        sheet.title = f'C 401-1 ({start // ROWS_PER_PAGE + 1})'
        sheet.sheet_view.showGridLines = False
        sheet.merge_cells('A2:M2')
        sheet['A2'] = TITLE
        sheet['A2'].font = Font(name='맑은 고딕', size=19)
        sheet['A2'].alignment = Alignment(horizontal='center', vertical='center')
        sheet.row_dimensions[2].height = 50
        sheet['A3'] = '( RT )'

        for cells, value in (
            ('A4:A5', '월.일'), ('B4:B5', '검사량'), ('C4:C5', 'RTK\n재검사'),
            ('D4:D5', '합계'), ('E4:L4', 'RTK 원인'), ('M4:M5', '비고'),
        ):
            sheet.merge_cells(cells)
            sheet[cells.split(':')[0]] = value
        labels = ('센터\n미스', '농도\n(현상불량)', '마킹\n미스', '필름\n마크',
                  '취급\n부주의', '고객\n불만', '코드적용\n부적합', '기타')
        for col, label in enumerate(labels, 5):
            sheet.cell(5, col, label)
        sheet.row_dimensions[5].height = 34

        for row, (day, counts, notes) in enumerate(days[start:start + ROWS_PER_PAGE], FIRST_DATA_ROW):
            original, retest, *causes = counts
            for col, value in enumerate((day, original, retest, original + retest, *causes), 1):
                cell = sheet.cell(row, col, value)
                cell.number_format = 'm.d' if col == 1 else '#,##0;-#,##0;'
            labels = ('검사품', '검사회사', '적용규격', '검사자')
            remarks = '\n'.join(f'{label}: {", ".join(sorted(values))}'
                                for label, values in zip(labels, notes) if values)
            if remarks:
                sheet.cell(row, 13, remarks)
        for row in range(4, FOOTER_ROW):
            if row >= FIRST_DATA_ROW:
                sheet.row_dimensions[row].height = 45
            for col in range(1, 14):
                cell = sheet.cell(row, col)
                cell.border = border
                cell.font = Font(name='맑은 고딕', size=8 if row <= 5 or col == 13 else 10)
                cell.alignment = Alignment(horizontal='left' if col == 13 and row >= 6 else 'center',
                                           vertical='center', wrap_text=True)
        for col, width in enumerate((7, 8, 8, 8, 6, 8, 6, 6, 7, 6, 8, 6, 21), 1):
            sheet.column_dimensions[get_column_letter(col)].width = width
        for first, last, text, align in (
            ('A', 'D', '양식 C 401-1', 'left'), ('E', 'I', '서울검사(주)', 'center'),
            ('J', 'M', 'A4(210X297)', 'right'),
        ):
            sheet.merge_cells(f'{first}{FOOTER_ROW}:{last}{FOOTER_ROW}')
            cell = sheet[f'{first}{FOOTER_ROW}']
            cell.value = text
            cell.font = Font(name='맑은 고딕', size=9)
            cell.alignment = Alignment(horizontal=align, vertical='center')
        sheet.row_dimensions[FOOTER_ROW].height = 18
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = sheet.page_setup.fitToHeight = 1
        sheet.page_margins.top = sheet.page_margins.bottom = 0.4
        sheet.print_options.horizontalCentered = True
        sheet.print_area = f'A1:M{FOOTER_ROW}'
    return book


def show_rt_quality_export(app, parent):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from tkcalendar import DateEntry

    site = app.cb_daily_site.get().strip()
    if not site:
        messagebox.showwarning(TITLE, '현장을 먼저 선택해 주세요.', parent=parent)
        return
    date = app.ent_daily_date.get_date()
    dialog = tk.Toplevel(parent)
    dialog.title(f'{TITLE} (C 401-1)')
    dialog.transient(parent.winfo_toplevel())
    dialog.resizable(False, False)
    ttk.Label(dialog, text=f'현장: {site}').grid(row=0, column=0, columnspan=2, padx=12, pady=8)
    entries = []
    for row, label, day in ((1, '시작일', 1), (2, '종료일', date.day)):
        ttk.Label(dialog, text=label).grid(row=row, column=0, padx=12, pady=4)
        entry = DateEntry(dialog, date_pattern='yyyy-mm-dd', year=date.year, month=date.month, day=day)
        entry.grid(row=row, column=1, padx=12, pady=4)
        entries.append(entry)

    def export():
        try:
            start, end = (entry.get_date() for entry in entries)
            if start > end:
                messagebox.showwarning(TITLE, '종료일은 시작일 이후여야 합니다.', parent=dialog)
                return
            days = collect_rt_quality(app.daily_usage_df, site, start, end)
            if not days:
                messagebox.showinfo(TITLE, '선택한 기간에 출력할 RT 실적이 없습니다.', parent=dialog)
                return
            path = filedialog.asksaveasfilename(parent=dialog, title=TITLE, defaultextension='.xlsx',
                                                filetypes=[('Excel', '*.xlsx')],
                                                initialfile=f'C401-1_{start:%Y%m%d}_{end:%Y%m%d}.xlsx')
            if not path:
                return
            book = build_rt_quality_workbook(days)
            try:
                book.save(path)
            finally:
                book.close()
        except Exception as error:
            messagebox.showerror(TITLE, f'기록표를 저장하지 못했습니다.\n{error}', parent=dialog)
            return
        messagebox.showinfo(TITLE, f'기록표를 저장했습니다.\n{path}', parent=dialog)
        dialog.destroy()

    ttk.Button(dialog, text='엑셀 출력', command=export).grid(row=3, column=0, padx=8, pady=10)
    ttk.Button(dialog, text='닫기', command=dialog.destroy).grid(row=3, column=1, padx=8, pady=10)
    dialog.grab_set()
