"""Read-only checks on Central dashboard rows and saved site budgets."""
from collections import defaultdict
from datetime import date, timedelta
from math import isfinite

import pandas as pd


COSTS = ('노무비', '재료비', '경비', '외주비')
FIELDS = ('LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost')
DRIVERS = ('기성', '기본급', 'OT', '재료비', '경비(외주 포함)', '감가상각', '간접비')


def budget_comparison(record):
    """Keep missing amounts distinct from saved zeroes. Never mix site rows."""
    def amount(key):
        value = record.get(key)
        if pd.isna(value):
            return None
        try:
            n = float(str(value).replace(',', '').strip())
        except ValueError:
            return None
        return round(n) if isfinite(n) else None

    def amounts(prefix):
        costs = [amount(prefix + field) for field in FIELDS]
        total = sum(costs) if None not in costs else None
        revenue = amount(prefix + 'Revenue')
        profit = revenue - total if revenue is not None and total is not None else None
        return [*costs, total, revenue, profit]

    output = []
    for label, planned, actual in zip((*COSTS, '총원가', '매출', '영업이익'), amounts(''), amounts('Actual_')):
        delta = actual - planned if None not in (planned, actual) else None
        rate = actual / planned * 100 if planned and planned > 0 and actual is not None else None
        if delta is None:
            status = '금액 확인'
        elif label in ('매출', '영업이익'):
            status = '계획 미달' if delta < 0 else '계획 이상'
        else:
            status = '예산 초과' if delta > 0 else '예산 이내'
        output.append((label, planned, actual, delta, rate, status))
    return output


def review_issues(report, month):
    issues = []
    for row in report['daily_rows']:
        day = row['date']
        if month != '전체' and day[:7] != month:
            continue
        def add(category, reason, target):
            issues.append((day, category, reason, target))
        if not row['is_confirmed']:
            add('감독일보', '일일 원가가 있으나 감독일보 기성 미반영', '작업/감독일보')
        for issue in row.get('pricing_issues', ()):
            add('기성 단가', issue, '작업/감독일보' if '규격' in issue else '기성 정산 (NDT)')
        if row['is_confirmed'] and row['direct_cost'] == 0:
            add('원가', '직접원가 0원 · 작업자와 자재 사용 내역 확인', '현장별 일일 사용량 기입')
        elif row['is_confirmed'] and not row['worker_count'] and not row['outsource_cost']:
            add('작업자', '작업자 미집계 · 외주 여부 확인', '현장별 일일 사용량 기입')
        for source, name, qty, _, price, _ in row.get('material_details', ()):
            if qty > 0 and price <= 0:
                add('재료비', f'{source} · {name} 사용량 {qty:g} · 단가 확인', '공사실행예산서')
        for name, count, rate in row.get('equipment', ()):
            if count > 0 and rate <= 0:
                add('감가상각', f'{name} {count}대 · 원가 확인', '공사실행예산서')
        for worker, wage in row.get('wages', {}).items():
            if wage <= 0:
                add('노무비', f'{worker} · 일급 확인', '공사실행예산서')
    return sorted(set(issues), reverse=True)


def monthly_changes(rows, include_unlogged):
    totals = defaultdict(lambda: [0] * len(DRIVERS))
    pending = defaultdict(int)
    for row in rows:
        if not include_unlogged and not row['is_confirmed']:
            continue
        month = row['date'][:7]
        pending[month] += int(row['provisional'])
        for i, field in enumerate(('revenue', 'regular_labor', 'ot_cost', 'material_cost',
                                   'expense_cost', 'depreciation_cost', 'indirect_cost')):
            totals[month][i] += row[field]
    result = []
    for month in sorted(totals, reverse=True):
        values = totals[month]
        prev = (date.fromisoformat(month + '-01') - timedelta(days=1)).isoformat()[:7]
        previous = totals.get(prev)
        impacts = []
        if previous is not None:
            for i, label in enumerate(DRIVERS):
                change = values[i] - previous[i]
                impacts.append((label, previous[i], values[i], change if i == 0 else -change))
            impacts.sort(key=lambda line: abs(line[-1]), reverse=True)
        cost = sum(values[1:])
        result.append((month, values[0], cost, values[0] - cost, pending[month], impacts))
    return result
