"""Reconcile inspection-day estimates with approved work, without posting revenue."""
from collections import defaultdict
from datetime import date
from pathlib import Path

import pandas as pd

from ..site_profile import get_profile_data_dir
from .power_billing_claims import decimal, read_claim_history, won


PREFIX = "power-inspection:sinincheon:"


def source_id(row):
    value = str(row.get("ClientRequestID", "")).strip()
    return value[len(PREFIX):] if value.startswith(PREFIX) else ""


def claim_allocations(claim):
    """Apply each line's rounded amount once, even across dates and partial claims."""
    groups = defaultdict(list)
    for source in claim["sources"]:
        groups[source["scope"], source["method"]].append(source)
    allocations = []
    total = 0
    for line in claim["lines"]:
        quantity = decimal(line["quantity"])
        amount = decimal(line["amount"])
        total += amount
        used = paid = 0
        for source in groups.pop((line["scope"], line["method"]), []):
            part = decimal(source["quantity"])
            used += part
            if not source["id"] or not part or used > quantity:
                raise ValueError("기성 근거 번호 또는 배분 물량을 확인하세요.")
            cumulative = won(amount * used / quantity)
            allocations.append((date.fromisoformat(source["day"]), source["id"], cumulative - paid))
            paid = cumulative
        if used != quantity or paid != amount:
            raise ValueError("기성 승인 내역과 검사일보 배분 물량이 일치하지 않습니다.")
    if groups or total + decimal(claim["insurance"]) + decimal(claim["expense"]) != decimal(claim["supply"]):
        raise ValueError("기성 공급가액과 검사 내역을 대조할 수 없습니다.")
    return allocations


def amount(value):
    return 0 if pd.isna(value) else won(decimal(value))


def linked_stock_cost(row, costs):
    """Use stock quantities, never the number of inspection points."""
    from ..inspection_batch import saved_power_materials
    def stock_id(value):
        return str(value).strip().removesuffix(".0")
    prices = {stock_id(key): price for key, price in costs.items()}
    return sum(float(decimal(item["quantity"]) * decimal(prices.get(stock_id(item["id"]), 0)))
               for item in saved_power_materials(row))


def budget_chemicals(row, defaults):
    """Match an exact budget unit once per chemical without converting EA to CAN."""
    from ..inspection_batch import chemical_unit_key, linked_chemical_quantities, saved_supervisor_chemicals
    from ..models.stock_calculation import chemical_key
    _, stock = linked_chemical_quantities(row)
    reported = saved_supervisor_chemicals(row)
    quantities, notes = {}, set()
    for name in set(stock) | set(reported):
        by_unit = defaultdict(float)
        for unit, qty in stock.get(name, {}).items():
            by_unit[chemical_unit_key(unit)] += qty
        item = reported.get(name, {})
        report_unit = chemical_unit_key(item.get("unit", ""))
        matches = [(index, chemical_unit_key(unit)) for index, (_, spec, unit, _) in enumerate(defaults)
                   if chemical_key(spec) == name and chemical_unit_key(unit)]
        if len(matches) != 1:
            notes.add(f"{name} 예산 품목 확인 필요")
            continue
        index, unit = matches[0]
        if unit in by_unit:
            quantities[index] = by_unit[unit]
        elif unit == report_unit:
            quantities[index] = float(decimal(item["quantity"]))
        else:
            notes.add(f"{name} 단위 불일치로 집계 제외")
            continue
        if by_unit and item and (set(by_unit) != {report_unit}
                                 or by_unit[report_unit] != float(decimal(item["quantity"]))):
            basis = "재고" if unit in by_unit else "감독일보"
            notes.add(f"{name} 재고·감독일보 대조 필요 ({basis} 기준)")
    return quantities, notes


def recorded_overtime(row, day, overtime_seen):
    from ..inspection_batch import ot_amount
    total = 0
    for slot in range(1, 11):
        suffix = "" if slot == 1 else str(slot)
        raw = row.get("OT" + suffix)
        if pd.isna(raw) or not str(raw).strip():
            continue
        paid = round(ot_amount(raw))
        if not paid:
            continue
        name, interval = row.get("User" + suffix), row.get("WorkTime" + suffix)
        if pd.notna(name) and pd.notna(interval) and str(name).strip() and str(interval).strip():
            signature = day, str(row.get("Site", "")).strip(), str(name).strip(), "".join(str(interval).split())
            if signature in overtime_seen:
                continue
            overtime_seen.add(signature)
        total += paid
    return total


def daily_statement(profile, frame, start, end, allocated_cost=None):
    if profile.profile_id != "sinincheon" or start > end:
        raise ValueError("신인천 현장과 조회 기간을 확인하세요.")
    days = defaultdict(lambda: dict(count=0, fees=0, approved=0, missing=0, unpriced=0, overtime=0,
                                    cost=None, profit=None))
    linked = {}
    overtime_seen = set()
    for row in frame.to_dict("records"):
        if str(row.get("Site", "")).strip() != profile.work_site_name:
            continue
        day = pd.to_datetime(row["Date"], errors="coerce")
        if pd.isna(day):
            raise ValueError("작업일이 없는 신인천 일일기록을 확인하세요.")
        day = day.date()
        key = source_id(row)
        if key:
            if key in linked:
                raise ValueError(f"{day} 검사일보에 중복 연결된 일일기록이 있습니다.")
            linked[key] = day
        if start <= day <= end:
            item = days[day]
            item["count"] += 1
            item["fees"] += amount(row.get("검사비"))
            item["overtime"] += recorded_overtime(row, day, overtime_seen)
            if key and not amount(row.get("단가")):
                item["unpriced"] += 1

    folder = Path(get_profile_data_dir(profile))
    for path in sorted(p for p in folder.iterdir() if p.match("power_claims_*.json")):
        for claim in read_claim_history(path):
            for day, key, value in claim_allocations(claim):
                if key in linked and linked[key] != day and (start <= day <= end or start <= linked[key] <= end):
                    raise ValueError(f"{day} 기성 근거와 일일기록의 작업일이 다릅니다.")
                if start <= day <= end:
                    days[day]["approved"] += value
                    if key not in linked:
                        days[day]["missing"] += value

    workdays = [day for day in sorted(days) if days[day]["count"]]
    if allocated_cost is not None:
        if not workdays or allocated_cost <= 0:
            raise ValueError("사후 실행원가와 조회 기간의 일일기록을 확인하세요.")
        if any(item["unpriced"] for item in days.values()):
            raise ValueError("단가가 연결되지 않은 검사 건이 있어 손익 추정을 중단했습니다.")
        cost, remainder = divmod(allocated_cost, len(workdays))
        for index, day in enumerate(workdays):
            item = days[day]
            item["cost"] = cost + (index < remainder)
            item["profit"] = item["fees"] - item["cost"]
    return dict(sorted(days.items()))
