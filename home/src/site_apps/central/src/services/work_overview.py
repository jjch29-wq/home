"""Read-only tasks for the selected month and current inventory."""
from datetime import datetime
from types import SimpleNamespace
from functools import partial

import pandas as pd

from site_apps.central.src.models.material_model import _is_consumable_material_impl
from site_apps.central.src.models.stock_review import review_stock
from site_apps.central.src.services.inspection_review import compare_month
from site_apps.central.src.services.monthly_template import monthly_output
from site_apps.central.src.services.pnl_dashboard_service import build_pnl_report
from site_apps.central.src.services.pnl_review import review_issues
from site_apps.central.src.utils.helpers import clean_nan_impl, normalize_id


def snapshot(app):
    """Capture tables before dispatching work. No Tk objects go to the worker."""
    data = SimpleNamespace()
    for key in ('daily_usage_df', 'materials_df', 'transactions_df', 'budget_df', 'settings_df'):
        setattr(data, key, getattr(app, key).copy(deep=True))
    for key in ('vehicles', 'equipments', 'ndt_materials_all'):
        setattr(data, key, tuple(getattr(app, key, ())))
    salaries = app.get_base_salaries()
    data.get_base_salaries = lambda: salaries
    data.normalize_id = normalize_id
    data.clean_nan = partial(clean_nan_impl, data)
    data._is_consumable_material = partial(_is_consumable_material_impl, data)
    return data


def collect_overview(data, month, sources):
    sections = {}

    def add(key, title, unit, lines, target):
        items = list(lines)
        sections[key] = (title, f'{len(items)}{unit}', items, target, bool(items))

    def failed(key, title, error, target):
        sections[key] = (title, '조회 실패', [str(error)], target, True)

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
        failed('inspection', '검사 실적', exc, 'inspection')
        failed('cost', '기성·원가', exc, 'pnl')
    else:
        try:
            checks = compare_month(daily, history, month)
            add('inspection', '검사 실적 확인', '건',
                (f'{r.day}  ·  {r.method}  ·  {r.status}' for r in checks if r.status != '일치'), 'inspection')
        except Exception as exc:
            failed('inspection', '검사 실적', exc, 'inspection')
        try:
            report = build_pnl_report(history=history, daily_usage_df=daily, materials_df=materials,
                                      budget_df=budgets, settings_df=settings, vehicles=vehicles,
                                      billing_config=config, base_salaries=salaries, expected_quantities=expected,
                                      include_unlogged_days=True, target_ym=month)
            checks = review_issues(report, month)
            add('unbilled', '일보 저장 후 기성 미반영', '일',
                (day for day, kind, _, _ in checks if kind == '감독일보' and day in saved), 'pnl')
            add('rates', '기성 단가·규격 확인', '건',
                (f'{day}  ·  {reason}' for day, kind, reason, _ in checks if kind == '기성 단가'), 'pnl')
            add('cost', '원가·작업자 확인', '건',
                (f'{day}  ·  {kind}  ·  {reason}' for day, kind, reason, _ in checks
                 if kind not in ('감독일보', '기성 단가')), 'pnl')
        except Exception as exc:
            failed('cost', '기성·원가', exc, 'pnl')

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
        stock, ledger = review_stock(data)
        add('stock', '재고 부족·30일 내 예상', '품목',
            (f"{r['name']} {r['model']}  ·  {r['warehouse']}  ·  현재 {r['current_stock']:g} / 하한 {r['limit']:g}  ·  {', '.join(r['flags'])}"
             for r in stock if set(r['flags']) & {'음수 재고', '하한 미만', '30일 내 하한 예상'}), 'stock')
        add('ledger', '입출고·사용 이력 확인', '건',
            (f"{e['day'] or '날짜 없음'}  ·  {e['site']}  ·  {e['mid'] or e['orphan']}  ·  {', '.join(e['flags'])}"
             for e in ledger if e['flags']), 'stock')
    except Exception as exc:
        failed('stock', '재고·입출고', exc, 'stock')
    return sections
