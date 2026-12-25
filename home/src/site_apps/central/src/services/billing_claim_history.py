"""회차별 청구 내역. 일보의 행 순서와 단가 변경은 작업 식별에 사용하지 않는다."""
from datetime import date
from decimal import Decimal
import re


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
