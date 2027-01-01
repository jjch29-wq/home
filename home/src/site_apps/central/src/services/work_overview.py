"""Read-only tasks for the selected month and current inventory."""
from datetime import datetime
from types import SimpleNamespace
from functools import partial

import pandas as pd

from site_apps.central.src.models.material_model import _is_consumable_material_impl
from site_apps.central.src.models.stock_review import review_stock
from site_apps.central.src.services.inspection_review import compare_month
from site_apps.central.src.services.billing_claim_history import compare_claims
from site_apps.central.src.services.monthly_template import monthly_output
from site_apps.central.src.services.pnl_dashboard_service import build_pnl_report
from site_apps.central.src.services.pnl_review import review_issues
from site_apps.central.src.utils.helpers import clean_nan_impl, normalize_id


def stock_snapshot(app):
    """Capture tables before dispatching work. No Tk objects go to the worker."""
    data = SimpleNamespace()
    for key in ('daily_usage_df', 'materials_df', 'transactions_df'):
        setattr(data, key, getattr(app, key).copy(deep=True))
    for key in ('vehicles', 'equipments', 'ndt_materials_all'):
        setattr(data, key, tuple(getattr(app, key, ())))
    data.normalize_id = normalize_id
    data.clean_nan = partial(clean_nan_impl, data)
    data._is_consumable_material = partial(_is_consumable_material_impl, data)
    return data


def snapshot(app):
    data = stock_snapshot(app)
    for key in ('budget_df', 'settings_df'):
        setattr(data, key, getattr(app, key).copy(deep=True))
    salaries = app.get_base_salaries()
    data.get_base_salaries = lambda: salaries
    return data


def stock_checks(data, month=None, cumulative=False):
    stock, ledger = review_stock(data)
    checks = {'음수 재고', '하한 미만', '30일 내 하한 예상', 'ID 확인', '하한 확인'}
    items = [
        f"{r['name']} {r['model']}  ·  {r['warehouse']}  ·  현재 {r['current_stock']:g} / 하한 {r['limit']:g}  ·  {', '.join(r['flags'])}"
        for r in stock if checks.intersection(r['flags'])]
    entries = []
    for e in ledger:
        if not e['flags']:
            continue
        if month and e['day']:
            period = e['day'][:7]
            if period > month or (not cumulative and period != month):
                continue
        entries.append(f"{e['day'] or '날짜 없음'}  ·  {e['site']}  ·  {e['mid'] or e['orphan']}  ·  {', '.join(e['flags'])}")
    return items, entries


def report_cross_checks(data, history, month, scope):
    """Check saved claims and the stock snapshot without touching live widgets."""
    from pathlib import Path
    import json
    from site_apps.central.src.data_sync import get_business_data_dir
    cumulative = scope == 'cumulative'
    issues = []
    try:
        path = Path(get_business_data_dir()) / 'config.json'
        if not path.exists():
            path = Path(__file__).resolve().parent.parent / 'config.json'
        config = json.loads(path.read_text(encoding='utf-8-sig'))
        issues.extend('[기성] ' + line for line in compare_claims(history, config, month, cumulative))
    except Exception as exc:
        issues.append(f'[기성] 대조 실패 · {exc}')
    try:
        items, entries = stock_checks(data, month, cumulative)
        issues.extend('[현재 재고] ' + line for line in items)
        issues.extend('[입출고] ' + line for line in entries)
    except Exception as exc:
        issues.append(f'[재고] 검증 실패 · {exc}')
    return issues


def month_quantities(history, month, expected):
    """Use the same carry-in, RT corrections and limits as the monthly workbook."""
    import re
    from site_apps.central.src.rt_quantities import corrected_rt_history
    from site_apps.central.src.services.monthly_report_manager import MonthlyReportManager
    from site_apps.central.src.services.report_checks import report_findings

    dates = sorted(day for day in history if re.fullmatch(r'\d{4}-\d{2}-\d{2}', day)
                   and day[:7] <= month)
    corrected = corrected_rt_history({day: history[day] for day in dates})
    manager = MonthlyReportManager(None)
    summary = manager._monthly_quantities(corrected, dates, month)
    return report_findings(corrected, dates, month, 'month', summary, expected,
                           manager._is_paut_retest, history)


def photo_findings(history, month, comparisons, history_path):
    """Flag absent registrations once per inspection day/method, plus broken file references."""
    from site_apps.central.src.data_sync import resolve_process_photo_path
    from site_apps.central.src.services.inspection_review import METHODS

    required = {(row.day, row.method) for row in comparisons if any(row.values)}
    registered = set()
    issues = []
    for day in sorted(history):
        if not day.startswith(month + '-'):
            continue
        for index, photo in enumerate(history[day].get('process_photos', []), 1):
            method = str(photo.get('process') or '').upper().strip()
            if method not in METHODS:
                issues.append(f'{day} · 사진 {index} · 검사방법 확인')
                continue
            registered.add((day, method))
            path = str(photo.get('file_path') or '')
            if not resolve_process_photo_path(history_path, path):
                joint = photo.get('joint_no') or f'사진 {index}'
                issues.append(f'{day} · {method} · {joint} · 사진 파일 없음 ({path or "경로 없음"})')
    issues.extend(f'{day} · {method} · 사진 미등록' for day, method in sorted(required - registered))
    return sorted(issues)


def collect_overview(data, month, sources, *, metrics=None):
    sections = {}
    if metrics is not None:
        metrics.clear()

    def add(key, title, unit, lines, target):
        items = list(lines)
        sections[key] = (title, f'{len(items)}{unit}', items, target, bool(items))

    def failed(key, title, error, target):
        sections[key] = (title, '조회 실패', [str(error)], target, True)

    def failed_pnl(error):
        failed('unbilled', '일보 저장 후 기성 미반영', error, 'pnl')
        failed('rates', '기성 단가·규격 확인', error, 'pnl')
        failed('cost', '원가·작업자 확인', error, 'pnl')

    try:
        history, daily, materials, budgets, settings, vehicles, config, salaries, expected = sources(data, strict=True)
        if not isinstance(history, dict) or any(not isinstance(v, dict) for v in history.values()):
            raise ValueError('작업일보 이력 형식을 확인하세요.')
        days = set()
        if not daily.empty:
            dates = pd.to_datetime(daily['Date'], errors='coerce', format='mixed')
            days = {d for d in dates.dropna().dt.strftime('%Y-%m-%d') if d.startswith(month+'-')}
        saved = {k for k, v in history.items() if k.startswith(month+'-') and v}
        add('log', '작업/감독일보 미저장', '일', sorted(days - saved, reverse=True), 'log')
    except Exception as exc:
        failed('log', '작업/감독일보', exc, 'log')
        failed('quantity', '전월·금월 누계 및 상세', exc, 'inspection')
        failed('limit', '계약 예상량 초과', exc, 'pnl')
        failed('photos', '공정사진 확인', exc, 'log')
        failed('inspection', '검사 실적', exc, 'inspection')
        failed('claims', '일보·기성 수량 대조', exc, 'billing')
        failed_pnl(exc)
    else:
        try:
            add('claims', '일보·기성 수량 대조', '건', compare_claims(history, config, month), 'billing')
        except Exception as exc:
            failed('claims', '일보·기성 수량 대조', exc, 'billing')
        try:
            from site_apps.central.src.data_sync import get_history_path
            from site_apps.central.src.reference_data import reference_data_path
            if saved:
                limits = expected if reference_data_path(get_history_path()).exists() else {}
                issues, overruns = month_quantities(history, month, limits)
                add('quantity', '전월·금월 누계 및 상세', '건', issues, 'inspection')
                add('limit', '계약 예상량 초과', '규격', overruns, 'pnl')
            else:
                for key, title in [('quantity', '전월·금월 누계 및 상세'), ('limit', '계약 예상량 초과')]:
                    sections[key] = (title, '자료 없음', ['조회 월에 저장된 작업일보가 없습니다.'], 'log', True)
        except Exception as exc:
            failed('quantity', '전월·금월 누계 및 상세', exc, 'inspection')
            failed('limit', '계약 예상량 초과', exc, 'pnl')
        try:
            checks = compare_month(daily, history, month)
            add('inspection', '검사 실적 확인', '건',
                (f'{r.day}  ·  {r.method}  ·  {r.status}' for r in checks if r.status != '일치'), 'inspection')
        except Exception as exc:
            failed('inspection', '검사 실적', exc, 'inspection')
            failed('photos', '공정사진 확인', exc, 'log')
        else:
            try:
                add('photos', '공정사진 확인', '건', photo_findings(history, month, checks, get_history_path()), 'log')
            except Exception as exc:
                failed('photos', '공정사진 확인', exc, 'log')
        try:
            report = build_pnl_report(history=history, daily_usage_df=daily, materials_df=materials,
                                      budget_df=budgets, settings_df=settings, vehicles=vehicles,
                                      billing_config=config, base_salaries=salaries, expected_quantities=expected,
                                      include_indirect=False, include_unlogged_days=True, target_ym=month)
            if metrics is not None:
                metrics.update(report['summary'])
            checks = review_issues(report, month)
            add('unbilled', '일보 저장 후 기성 미반영', '일',
                (day for day, kind, _, _ in checks if kind == '감독일보' and day in saved), 'pnl')
            add('rates', '기성 단가·규격 확인', '건',
                (f'{day}  ·  {reason}' for day, kind, reason, _ in checks if kind == '기성 단가'), 'pnl')
            add('cost', '원가·작업자 확인', '건',
                (f'{day}  ·  {kind}  ·  {reason}' for day, kind, reason, _ in checks
                 if kind not in ('감독일보', '기성 단가')), 'pnl')
        except Exception as exc:
            failed_pnl(exc)

        # Preserve actual findings, failures and the existing batch warning policy.
        if not days and not saved:
            for key in ('log', 'claims', 'inspection', 'photos', 'unbilled', 'rates', 'cost'):
                if key in sections and not sections[key][-1]:
                    title, _, _, target, warn = sections[key]
                    sections[key] = (title, '자료 없음',
                                     ['조회 월의 일일 사용량과 저장된 작업일보가 없어 점검할 수 없습니다.'],
                                     target, warn)

    try:
        path = monthly_output(month)
        if path is None:
            state, lines = '출력 기록 없음', ['이 PC에서 기능 적용 후 저장한 해당 월 보고서만 확인합니다. 전체 누적 출력은 제외합니다.']
        elif path.is_file():
            modified = datetime.fromtimestamp(path.stat().st_mtime).strftime('%Y-%m-%d %H:%M')
            state, lines = '파일 있음', [f'최종 수정 {modified}  ·  {path}', '최신 실적 반영 여부는 검사 실적 검증에서 엑셀과 비교하세요.']
        else:
            state, lines = '파일 확인', [f'저장한 파일이 이동되었거나 접근할 수 없습니다.  {path}']
        sections['report'] = ('월간진도보고서', state, lines, 'report', state != '파일 있음')
    except Exception as exc:
        failed('report', '월간진도보고서', exc, 'report')

    try:
        items, entries = stock_checks(data)
        add('stock', '현재 재고·30일 내 예상', '품목', items, 'stock')
        add('ledger', '입출고·사용 이력 확인', '건', entries, 'stock')
    except Exception as exc:
        failed('stock', '현재 재고·30일 내 예상', exc, 'stock')
        failed('ledger', '입출고·사용 이력 확인', exc, 'stock')
    return sections
