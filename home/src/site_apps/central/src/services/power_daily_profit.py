"""Reconcile inspection-day estimates with approved work, without posting revenue."""
from collections import defaultdict
from datetime import date
import json
from pathlib import Path
import re

import pandas as pd

from ..site_profile import get_power_report_data_dir, get_profile_data_dir
from .power_billing_claims import decimal, read_claim_history, won


PREFIX = "power-inspection:sinincheon:"
ALL_SCOPES_LABEL = "1~4CC 전체"
DEFAULT_SCOPES = ("1CC", "2CC", "3CC", "4CC")
_SCOPE_NOTE_RE = re.compile(r"\b([1-4]CC)\b")


def _load_design_data(profile):
    if getattr(profile, "profile_id", "") != "sinincheon":
        return None
    try:
        from ..power_billing_view import design_path

        path = design_path(profile)
        if not path.is_file():
            return None
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError, TypeError):
        return None


def power_budget_scopes(profile) -> list[str]:
    design = _load_design_data(profile)
    sections = design.get("sections", {}) if isinstance(design, dict) else {}
    return list(sections.keys()) if sections else list(DEFAULT_SCOPES)


def power_budget_targets(profile, budget_df=None) -> list[str]:
    """Return ordered CC-unit budget targets for Sinincheon plus any legacy saved names."""
    targets = [ALL_SCOPES_LABEL, *power_budget_scopes(profile)]
    if budget_df is not None and not budget_df.empty and "Site" in budget_df.columns:
        for raw in budget_df["Site"].dropna().astype(str):
            name = raw.strip()
            if name and name.lower() != "nan" and name not in targets:
                targets.append(name)
    return targets


def normalize_power_scope(target: str | None, profile=None) -> str | None:
    """Return canonical CC scope ('1CC'..'4CC') or None for full-contract / site-wide scope."""
    text = str(target or "").strip()
    work_site = getattr(profile, "work_site_name", "신인천") if profile is not None else "신인천"
    if not text or text in ("전체", ALL_SCOPES_LABEL, work_site, "신인천"):
        return None
    return text


def power_contract_supply(profile, target: str | None) -> dict | None:
    """Return contract fee, insurance, and supply (fee + insurance) for a CC scope or full 1~4CC."""
    design = _load_design_data(profile)
    if not isinstance(design, dict):
        return None
    sections = design.get("sections") or {}
    rates = design.get("rates") or {}
    scope = normalize_power_scope(target, profile)
    if scope is None:
        design_fees = design.get("design_fees")
        if not isinstance(design_fees, dict) or "insurance" not in design:
            return None
        fees_val = sum(float(v) for v in design_fees.values())
        ins_val = float(design["insurance"])
        return {
            "scope": ALL_SCOPES_LABEL,
            "fees": round(fees_val),
            "insurance": round(ins_val),
            "supply": round(fees_val + ins_val),
        }
    if scope not in sections:
        return None
    section = sections[scope]
    qty_map = section.get("qty") or {}
    if not rates or "insurance" not in section:
        return None
    fees_val = sum(float(qty) * float(rates[m]) for m, qty in qty_map.items() if m in rates)
    ins_val = float(section["insurance"])
    return {
        "scope": scope,
        "fees": round(fees_val),
        "insurance": round(ins_val),
        "supply": round(fees_val + ins_val),
    }


def load_inspection_scope_map(profile) -> dict[str, str]:
    """Map inspection row IDs from saved power_inspection_*.json files to CC scopes."""
    if getattr(profile, "profile_id", "") != "sinincheon":
        return {}
    try:
        folder = get_power_report_data_dir(profile)
    except (OSError, ValueError):
        return {}
    if not folder.is_dir():
        return {}
    from ..power_inspection_log import inspection_scope, read_rows

    mapping = {}
    for path in sorted(folder.glob("power_inspection_*.json")):
        try:
            for item in read_rows(path):
                key = str(item.get("id", "")).strip()
                scope = inspection_scope(item)
                if key and scope:
                    mapping[key] = scope
        except (OSError, ValueError, TypeError):
            continue
    return mapping


def row_power_scope(row, scope_map: dict[str, str] | None = None) -> str:
    """Resolve CC scope ('1CC'..'4CC') for a DailyUsage record."""
    sid = source_id(row)
    if sid and scope_map and sid in scope_map:
        return scope_map[sid]
    for field in ("구간", "Note", "Site"):
        raw = row.get(field)
        if pd.isna(raw):
            continue
        match = _SCOPE_NOTE_RE.search(str(raw))
        if match:
            return match.group(1)
    return ""


def filter_power_daily_rows(profile, df: pd.DataFrame, start_date, end_date, target: str | None) -> pd.DataFrame:
    """Filter Sinincheon DailyUsage rows by date range and CC unit (or all 1~4CC)."""
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df.iloc[0:0].copy()
    work = df.copy()
    if "Site" not in work.columns and "현장" in work.columns:
        work["Site"] = work["현장"]
    if "Date" not in work.columns and "날짜" in work.columns:
        work["Date"] = work["날짜"]
    dates = pd.to_datetime(work["Date"], errors="coerce").dt.normalize()
    work["_date"] = dates
    work["_date_ts"] = dates
    start_ts = pd.to_datetime(start_date).normalize()
    end_ts = pd.to_datetime(end_date).normalize()
    mask = dates.notna() & (dates >= start_ts) & (dates <= end_ts)
    work = work[mask].copy()
    if work.empty:
        return work

    scope = normalize_power_scope(target, profile)
    valid_scopes = set(power_budget_scopes(profile))
    if scope is None:
        if str(target or "").strip() not in ("", "전체") and "Site" in work.columns:
            work_site = getattr(profile, "work_site_name", "신인천")
            site_vals = work["Site"].astype(str).str.strip()
            work = work[site_vals.isin({work_site, "신인천", ALL_SCOPES_LABEL, *valid_scopes})].copy()
        return work

    if scope in valid_scopes:
        scope_map = load_inspection_scope_map(profile)
        keep = [row_power_scope(rec, scope_map) == scope for rec in work.to_dict("records")]
        return work.loc[keep].copy()

    if "Site" in work.columns:
        return work[work["Site"].astype(str).str.strip() == scope].copy()
    return work.iloc[0:0].copy()


def summarize_power_scopes(profile, df: pd.DataFrame, start_date, end_date) -> list[dict]:
    """Return record count and fee sum for 1~4CC 전체 and each CC unit in one pass."""
    scopes = power_budget_scopes(profile)
    counts = {s: 0 for s in scopes}
    fees = {s: 0 for s in scopes}
    all_rows = filter_power_daily_rows(profile, df, start_date, end_date, ALL_SCOPES_LABEL)
    total_count = 0
    total_fees = 0
    if not all_rows.empty:
        scope_map = load_inspection_scope_map(profile)
        for rec in all_rows.to_dict("records"):
            fee = amount(rec.get("검사비"))
            total_count += 1
            total_fees += fee
            sc = row_power_scope(rec, scope_map)
            if sc in counts:
                counts[sc] += 1
                fees[sc] += fee
    summary = [{"scope": ALL_SCOPES_LABEL, "count": total_count, "fees": total_fees}]
    for sc in scopes:
        summary.append({"scope": sc, "count": counts[sc], "fees": fees[sc]})
    return summary


def source_id(row):
    value = str(row.get("ClientRequestID", "")).strip()
    return value[len(PREFIX):] if value.startswith(PREFIX) else ""


def claim_allocations(claim, scope=None):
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
            if scope is None or line["scope"] == scope:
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


def daily_statement(profile, frame, start, end, allocated_cost=None, scope=None):
    if profile.profile_id != "sinincheon" or start > end:
        raise ValueError("신인천 현장과 조회 기간을 확인하세요.")
    target_scope = normalize_power_scope(scope, profile)
    scope_map = load_inspection_scope_map(profile) if target_scope else None
    days = defaultdict(lambda: dict(count=0, fees=0, approved=0, missing=0, unpriced=0, overtime=0,
                                    cost=None, profit=None))
    linked = {}
    overtime_seen = set()
    for row in frame.to_dict("records"):
        if str(row.get("Site", "")).strip() != profile.work_site_name:
            continue
        if target_scope and row_power_scope(row, scope_map) != target_scope:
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
            for day, key, value in claim_allocations(claim, scope=target_scope):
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
