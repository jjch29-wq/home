"""Read-only checks of Central work logs before monthly report export."""
from collections import defaultdict
from datetime import date
from math import isfinite

from site_apps.central.src.rt_quantities import rt_counts
from site_apps.central.src.services.inspection_review import REPORT_KEYS


def check_report(history, dates, month, scope, summary, expected, is_retest, saved=None):
    issues, overruns = report_findings(history, dates, month, scope, summary, expected, is_retest, saved)
    return issues + overruns


def report_findings(history, dates, month, scope, summary, expected, is_retest, saved=None):
    """Use corrected quantities, with prior days as carry-in context only."""
    issues = []
    if dates and dates[-1][:7] != month:
        issues.append(f'{month} 작업일보가 없습니다. 마지막 기록은 {dates[-1]}입니다.')
    previous = {}
    joints = {}
    totals = defaultdict(float)
    keys = {key for group in REPORT_KEYS.values() for key in group}

    def amount(value, label, report=True):
        raw = str(value if value is not None else '').strip().replace(',', '')
        if raw in ('', '-'):
            return 0.0
        try:
            n = float(raw)
            if isfinite(n) and n >= 0:
                return n
        except ValueError:
            pass
        if report:
            issues.append(f'{label} · 수량 확인 ({value})')
        return 0.0

    def compare(label, left, right):
        if round(left, 4) != round(right, 4):
            issues.append(f'{label} · {left:,.4f} ≠ {right:,.4f}')

    for day in dates:
        selected = scope == 'cumulative' or day[:7] == month
        data = history[day]
        if selected:
            try:
                date.fromisoformat(day)
            except ValueError:
                issues.append(f'{day} · 날짜 확인')
        daily = defaultdict(float)
        for key, row in data.get('qty_data', {}).items():
            if key not in keys:
                continue
            label = f'{day}  {key}'
            opening, work, closing = (
                amount(row.get(field), f'{label} {field}', selected)
                for field in ('전일누계', '금일작업', '총누계'))
            if selected:
                if saved and key.startswith('RT_'):
                    original = saved[day]['qty_data'][key]
                    for field, corrected in (('전일누계', opening), ('금일작업', work), ('총누계', closing)):
                        stored = amount(original.get(field), f'{label} {field} 저장값')
                        compare(f'{label}  {field} 저장값 / RT 보정값', stored, corrected)
                if key in previous:
                    prior, balance = previous[key]
                    compare(f'{label}  {prior} 총누계 / 전일누계', balance, opening)
                compare(f'{label}  전일누계+금일작업 / 총누계', opening + work, closing)
                daily[key.split('_')[0]] += work
            previous[key] = day, closing
        if not selected:
            continue
        details = defaultdict(float)
        for pos, row in enumerate(data.get('ndt_results', []), 1):
            method = str(row.get('검사방법') or '').strip().upper()
            label = f'{day}  {method} {pos}행'
            if method not in REPORT_KEYS:
                if any(row.get(k) for k in ('라인번호', 'Joint No.', 'RT_OR', 'MT', 'PT', 'PAUT')):
                    issues.append(f'{label} · 검사방법 확인')
                continue
            qty = rt_counts(row)[0] if method == 'RT' else amount(row.get(method), label)
            if not qty:
                continue
            company, section, line, joint = (
                str(row.get(k) or '').strip().upper()
                for k in ('업체', '구간', '라인번호', 'Joint No.'))
            if not company:
                issues.append(f'{label} · 업체 누락으로 상세표에서 제외')
                continue
            details[method] += qty
            if line and joint and not is_retest(row):
                tapping = tuple(str(row.get(k) or '').strip()
                                for k in ('핫태핑개소', '핫태핑차수'))
                identity = method, company, section, line, joint, tapping
                if identity in joints:
                    issues.append(f'{label} · 중복 후보 {company} {section} {line} {joint} '
                                  f'(첫 기록 {joints[identity]})')
                else:
                    joints[identity] = f'{day} {pos}행'
        for method in REPORT_KEYS:
            compare(f'{day}  {method}  검사 상세 / 금일작업', details[method], daily[method])
            totals[method] += details[method]

    overruns = []
    for method, group in REPORT_KEYS.items():
        reported = 0
        for key in group:
            if key not in summary:
                continue
            row = summary[key]
            opening, work, closing = (amount(row[k], key, False)
                                      for k in ('전월누계', '금월작업', '총누계'))
            compare(f'{month}  {key}  전월누계+금월작업 / 총누계', opening + work, closing)
            reported += closing if scope == 'cumulative' else work
            limit = amount(expected.get(key) or row.get('예상량'), key, False)
            if 0 < limit < round(closing, 4):
                overruns.append(f'{key} · 예상량 초과  {closing:g} / {limit:g}')
        compare(f'{method}  상세 합계 / 물량표', totals[method], reported)
    return issues, overruns
