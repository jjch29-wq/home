"""회차별 청구 내역. 일보의 행 순서와 단가 변경은 작업 식별에 사용하지 않는다."""
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
import re
from collections import defaultdict
from calendar import monthrange


def claim_key(row):
    def clean(value):
        return " ".join(str(value or "").split()).casefold()

    day = date.fromisoformat(str(row["date"])).isoformat()
    company = row.get("actual_company") or row.get("company")
    section, line = row.get("section"), row.get("line")
    return (day, clean(company), clean(row.get("loc_type")), clean(section), clean(line),
            clean(row.get("work_category")), clean(row.get("ndt_type")),
            clean(row.get("material_type")), clean(row.get("work_time")),
            clean(row.get("loc")) if not (section or line) else "")


def claim_snapshot(rows):
    items = []
    for row in rows:
        key = claim_key(row)
        labels = [row.get('actual_company') or row.get('company'), row.get('loc_type'),
                  row.get('section'), row.get('line'), row.get('work_category'),
                  row.get('ndt_type'), row.get('material_type'), row.get('work_time')]
        items.append(dict(key=list(key), qty=str(row['qty']), unit=row.get('unit'),
                          labels=[str(value or '').strip() for value in labels]))
    return items


@dataclass(frozen=True)
class Balance:
    key: tuple
    logged: Decimal
    previous: Decimal
    draft: Decimal
    rounds: tuple
    flags: tuple

    @property
    def total(self):
        return self.previous + self.draft

    @property
    def remaining(self):
        return self.logged - self.total

    @property
    def unit(self):
        return '매' if self.key[5] == 'rt' else 'm'


def claim_balances(history, config, month, cumulative=False):
    """Compare the same inspection identity across saved logs, prior rounds and the draft."""
    from site_apps.central.src.services.billing_work_log_import import group_work_log_quantities
    first = date.fromisoformat(month + '-01')
    start = '' if cumulative else first.isoformat()
    end = first.replace(day=monthrange(first.year, first.month)[1]).isoformat()
    quantities = defaultdict(lambda: [Decimal(0), Decimal(0), Decimal(0)])
    rounds = defaultdict(set)
    locations = defaultdict(set)

    def add(key, amount, index, number=None):
        day, company, location, section, line, category, method, material, shift, fallback = key
        if not start <= date.fromisoformat(day).isoformat() <= end:
            return
        # Work logs have no contract location type. Flag ambiguous locations.
        identity = day, company, section, line, category, method, material, shift
        qty = Decimal(str(amount).replace(',', ''))
        if not qty.is_finite() or qty < 0:
            raise ValueError(f'{day} {method} 기성 수량을 확인하세요.')
        if not qty:
            return
        quantities[identity][index] += qty
        if number is not None:
            rounds[identity].add(str(number))
        if location:
            locations[identity].add(location)

    groups = group_work_log_quantities({d: v for d, v in history.items() if d <= end}, start, end)
    for (day, company, category, method, material, shift, section, line), group in groups.items():
        key = claim_key(dict(date=day, company=company, section=section, line=line,
                             work_category=category, ndt_type=method, material_type=material,
                             work_time=shift))
        add(key, group['qty'], 0)
    state = config.get('BILLING_STATE', {})
    for number, items in state.get('claims', {}).items():
        for item in items:
            add(item['key'], item['qty'], 1, number)
    for record in config.get('BILLING_RECORDS', []):
        add(claim_key(record), record['qty'], 2)

    balances = []
    for key, values in sorted(quantities.items()):
        logged, closed, draft = (v.quantize(Decimal('0.0001')) for v in values)
        flags = []
        if not logged:
            flags.append('일보 내역 없음')
        elif not (closed or draft):
            flags.append('기성 미등록')
        elif logged != closed + draft:
            flags.append('수량 차이')
        if closed and draft:
            flags.append('완료·작성 중 중복 확인')
        if len(rounds[key]) > 1:
            flags.append('회차 간 중복 확인')
        if len(locations[key]) > 1:
            flags.append('계약 위치 구분 확인')
        balances.append(Balance(key, logged, closed, draft, tuple(sorted(rounds[key], key=int)), tuple(flags)))
    return balances


def compare_claims(history, config, month, cumulative=False):
    issues = []
    for row in claim_balances(history, config, month, cumulative):
        if row.flags:
            label = ' '.join(part for part in row.key if part)
            numbers = ', '.join(f'{n}회' for n in row.rounds)
            issues.append(f"{label} · {', '.join(row.flags)} · 일보 {row.logged} / "
                          f"청구 완료 {row.previous} {numbers} / 작성 중 {row.draft} ({row.unit})")
    return issues


def claim_display(item):
    day, company, location, section, line, category, method, material, shift, fallback = item['key']
    if item.get('labels'):
        company, location, section, line, category, method, material, shift = item['labels']
    else:
        company = re.sub(r'^[a-z]+', lambda match: match.group().upper(), company)
        section = section.replace('sec.', 'Sec.')
        line = line.upper()
        material = material.replace('a', 'A').replace('mt', 'MT').replace('pt', 'PT')
    method = method.upper()
    unit = item.get('unit') or {'RT': '매', 'PAUT': 'M', 'MT': 'M', 'PT': 'M', 'UT': 'M'}.get(method, '')
    qty = Decimal(item['qty'])
    amount = f'{qty:,.0f}' if unit == '매' and qty == int(qty) else f'{qty:,.4f}'
    return (day, company, location, section, line or fallback, category, method, material, shift, amount, unit)


def split_claims(rows, claims):
    claimed = {}
    for number, items in claims.items():
        for item in items:
            claimed.setdefault(tuple(item["key"]), []).append((number, Decimal(item["qty"])))
    fresh, conflicts = [], []
    for row in rows:
        matches = claimed.get(claim_key(row)) if claims else None
        if not matches:
            fresh.append(row)
            continue
        rounds = ", ".join(f"제{n}회" for n, _ in matches)
        status = "청구 완료" if sum(q for _, q in matches) == Decimal(str(row["qty"])) else "수량 변경 확인"
        conflicts.append(f"{row['date']} {row.get('company', '')} {row.get('section', '')} "
                         f"{row.get('line', '')} {row.get('ndt_type', '')} · {rounds} {status}")
    return fresh, conflicts
