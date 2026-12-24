"""회차별 청구 내역. 일보의 행 순서와 단가 변경은 작업 식별에 사용하지 않는다."""
from datetime import date
from decimal import Decimal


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
    return [dict(key=list(claim_key(row)), qty=str(row["qty"])) for row in rows]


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
