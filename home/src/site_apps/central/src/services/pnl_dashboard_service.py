"""Daily & monthly P&L (기성 vs 투입원가) and quota-alert calculations for Central site.

Pure data service with no Tkinter dependencies. Role separation:
1. Supervisor work-log (`daily_work_history.json` / 감독일보) -> 100% strict source of truth
   for work quantities:
   - Expected billing revenue (`예상 기성액`, matching `기성 정산 (NDT)`)
   - RT exposed film sheet count (`RT 필름·현상정착액` 매수 기준)
   - Contract expected-quantity exhaustion alerts (`계약 예상물량 소진 경보`)
2. Daily usage log (`daily_usage_df` / 일일일보) -> source of truth for field input resources:
   - Workers & deduplicated daily regular labor (`annual_salary / 240`)
   - Deduplicated OT allowance
   - Vehicles (`차량유지비 6,667원/대·일` + `탑차/스타렉스` 감가상각)
   - Consumable materials (`NDT_*` MT/PT chemicals, general consumables) & travel/meal expenses
   - Combined with statutory 4대보험 (`10.8644%`), daily site consumables (`5,000원/일`),
     in-house Se-75 depreciation and optional HQ indirect (17%).
"""

from __future__ import annotations

import json
import re
from collections import defaultdict
from typing import Any, Mapping, Sequence

import pandas as pd

from site_apps.central.src.reference_data import (
    DEFAULT_EXPECTED_QUANTITIES,
    EXPECTED_QTY_ORDER,
)
from site_apps.central.src.rt_quantities import corrected_rt_history, rt_counts
from site_apps.central.src.services.ndt_calculator import calculate_billing, resolve_unit_costs


DEFAULT_BASE_SALARIES: dict[str, int] = {
    "이사": 58012500,
    "부장": 58012500,
    "차장": 50053500,
    "과장": 43228500,
    "대리": 39816000,
    "계장": 36403500,
    "주임": 32991000,
    "기사": 30712500,
}

ANNUAL_WORKING_DAYS = 240
INSURANCE_RATE = 0.108644
INDIRECT_COST_RATE = 0.17

SE75_PRICE = 10_300_000
SE75_LIFE = 0.5
SE75_DAILY = SE75_PRICE / (SE75_LIFE * 12 * 30)

DEFAULT_EXECUTION_RATES: dict[str, float] = {
    # 2) 재료비 (MaterialDetail index 0..9)
    "pt_cleaner": 2200.0,         # [0] PT 세척제 (CAN)
    "pt_penetrant": 2950.0,       # [1] PT 침투제 (CAN)
    "pt_developer": 2700.0,       # [2] PT 현상제 (CAN)
    "mt_white_paint": 3000.0,     # [3] MT 백색페인트 (CAN)
    "mt_black_powder": 2600.0,    # [4] MT 흑색/형광자분 (CAN)
    "rt_film": 1700.0,            # [5] RT 필름 (매)
    "glycerin": 100000.0,         # [6] 글리세린 20L (통)
    "rt_developer_chem": 23000.0, # [7] 필름 현상액 3L (250매당 1통)
    "rt_fixer_chem": 23000.0,     # [8] 필름 정착액 3L (250매당 1통)
    "rt_anti_drop": 3500.0,       # [9] 수적방지액 200mL (500매당 1통)
    # 3-(1) 현장 경비 (일별 단가)
    "vehicle_maint_daily": 6667.0,
    "consumables_daily": 3333.0,
    "welfare_daily": 1667.0,
    "isotope_daily": SE75_DAILY,
    # 3-(3) 외주 RT 기본 단가
    "outsource_rt_per_film": 15000.0,
    # 3-(5) 장비·차량 일별 감가상각 정밀 단가
    "dep_paut": 5333333.0 / 120.0,
    "dep_scanner_manual": 666667.0 / 120.0,
    "dep_scanner_cobra": 2000000.0 / 120.0,
    "dep_yoke": 2222.0 / 10.0,
    "dep_toptruck": 500000.0 / 30.0,
    "dep_starex": 2666667.0 / 160.0,
}

_MATERIAL_INDEX_KEYS: tuple[str, ...] = (
    "pt_cleaner",
    "pt_penetrant",
    "pt_developer",
    "mt_white_paint",
    "mt_black_powder",
    "rt_film",
    "glycerin",
    "rt_developer_chem",
    "rt_fixer_chem",
    "rt_anti_drop",
)


def _to_float(val: object) -> float:
    if val is None:
        return 0.0
    try:
        if pd.isna(val):
            return 0.0
    except Exception:
        pass
    text = str(val).replace(",", "").replace("원", "").replace("%", "").strip()
    if not text or text.lower() in ("nan", "none", "-"):
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def _clean_str(val: object) -> str:
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    text = str(val).strip()
    return "" if text.lower() in ("nan", "none") else text


def _parse_json_obj(raw: object) -> Any:
    text = _clean_str(raw)
    if not text or text in ("{}", "[]"):
        return None
    try:
        return json.loads(text)
    except Exception:
        return None


def resolve_execution_budget_rates(
    *,
    budget_df: pd.DataFrame | None = None,
    settings_df: pd.DataFrame | None = None,
) -> dict[str, float]:
    """Resolve material, site-expense, and depreciation daily rates from Budget/Settings."""
    rates = dict(DEFAULT_EXECUTION_RATES)

    if settings_df is not None and not settings_df.empty:
        for _, srow in settings_df.iterrows():
            cat = _clean_str(srow.get("Category", ""))
            name = _clean_str(srow.get("Name", ""))
            spec = _clean_str(srow.get("Spec", ""))
            val = _to_float(srow.get("Rate", 0))
            if val <= 0:
                continue
            if cat == "Material":
                label = f"{name} {spec}"
                if "세척" in label:
                    rates["pt_cleaner"] = val
                elif "침투" in label:
                    rates["pt_penetrant"] = val
                elif "현상액" in label:
                    rates["rt_developer_chem"] = val
                elif "현상" in label:
                    rates["pt_developer"] = val
                elif "백색" in label or "페인트" in label:
                    rates["mt_white_paint"] = val
                elif "자분" in label:
                    rates["mt_black_powder"] = val
                elif "필름" in label or "MX125" in label.upper():
                    rates["rt_film"] = val
                elif "글리세" in label:
                    rates["glycerin"] = val
                elif "정착" in label:
                    rates["rt_fixer_chem"] = val
                elif "수적" in label:
                    rates["rt_anti_drop"] = val
            elif cat == "Outsource" and ("방사선" in spec or "RT" in spec.upper() or "케이엔디" in name):
                rates["outsource_rt_per_film"] = val

    if budget_df is not None and not budget_df.empty:
        target_row = None
        if "Site" in budget_df.columns:
            for preferred in ("중앙지사", "전체"):
                matched = budget_df[budget_df["Site"].astype(str).str.strip() == preferred]
                if not matched.empty:
                    target_row = matched.iloc[0]
                    break
        if target_row is None:
            target_row = budget_df.iloc[0]

        for mat_col in ("MaterialDetail", "Actual_MaterialDetail"):
            mat_list = _parse_json_obj(target_row.get(mat_col))
            if isinstance(mat_list, list):
                for idx, key in enumerate(_MATERIAL_INDEX_KEYS):
                    if idx < len(mat_list) and isinstance(mat_list[idx], Mapping):
                        p = _to_float(mat_list[idx].get("price", 0))
                        if p > 0:
                            rates[key] = p

        for exp_col in ("ExpenseDetail", "Actual_ExpenseDetail"):
            exp_obj = _parse_json_obj(target_row.get(exp_col))
            if not isinstance(exp_obj, Mapping):
                continue

            for s_item in exp_obj.get("site_expense", []) or []:
                if not isinstance(s_item, Mapping):
                    continue
                cat_name = _clean_str(s_item.get("cat", s_item.get("item", "")))
                unit = _clean_str(s_item.get("unit", ""))
                price = _to_float(s_item.get("price", 0))
                if price <= 0:
                    continue
                daily_p = (price / 30.0) if unit == "개월" else price
                if "차량유지" in cat_name:
                    rates["vehicle_maint_daily"] = round(daily_p)
                elif "소모품" in cat_name:
                    rates["consumables_daily"] = round(daily_p)
                elif "복리후생" in cat_name:
                    rates["welfare_daily"] = round(daily_p)

            precise_list = exp_obj.get("_depreciation_precise_rates")
            dep_items = exp_obj.get("depreciation", []) or []
            for idx, d_item in enumerate(dep_items):
                if not isinstance(d_item, Mapping):
                    continue
                iname = _clean_str(d_item.get("item", "")).upper()
                rate_val = 0.0
                if isinstance(precise_list, list) and idx < len(precise_list):
                    rate_val = _to_float(precise_list[idx])
                if rate_val <= 0:
                    rate_val = _to_float(d_item.get("rate", 0))
                if rate_val <= 0:
                    continue
                iname_nospace = iname.replace(" ", "")
                if "SCANNER(MANUAL)" in iname_nospace:
                    rates["dep_scanner_manual"] = rate_val
                elif "SCANNER(COBRA)" in iname_nospace:
                    rates["dep_scanner_cobra"] = rate_val
                elif "PAUT" in iname_nospace:
                    rates["dep_paut"] = rate_val
                elif "YOKE" in iname_nospace:
                    rates["dep_yoke"] = rate_val
                elif "탑차" in iname:
                    rates["dep_toptruck"] = rate_val
                elif "스타렉스" in iname:
                    rates["dep_starex"] = rate_val

    return rates


def _parse_ot_amount(raw_ot: object) -> int:
    text = _clean_str(raw_ot)
    if not text:
        return 0
    if "(" in text and "원)" in text:
        try:
            amt_part = text.split("(", 1)[1].split("원", 1)[0]
            return int(round(_to_float(amt_part)))
        except Exception:
            return 0
    num = _to_float(text)
    if num > 100:
        return int(round(num))
    if num > 0:
        evening = min(num, 4.0)
        night = max(0.0, num - 4.0)
        return int(round(evening * 4000 + night * 5000))
    return 0


def extract_worker_rank(worker_label: str, base_salaries: Mapping[str, Any] | None = None) -> str:
    """Extract rank title (e.g. '부장' from '부장 주진철'), defaulting to '기사'."""
    salaries = base_salaries or DEFAULT_BASE_SALARIES
    clean = re.sub(r"^\((주간|야간|휴일)\)\s*", "", str(worker_label or "").strip())
    clean = clean.replace("[", "").replace("]", "").strip()
    if not clean:
        return "기사"
    first_token = clean.split()[0]
    if first_token in salaries:
        return first_token
    for rank in salaries:
        if clean.startswith(rank):
            return rank
    return "기사"


def daily_regular_wage(worker_label: str, base_salaries: Mapping[str, Any] | None = None) -> int:
    salaries = base_salaries or DEFAULT_BASE_SALARIES
    rank = extract_worker_rank(worker_label, salaries)
    annual = _to_float(salaries.get(rank, DEFAULT_BASE_SALARIES.get("기사", 30712500)))
    if annual <= 0:
        annual = float(DEFAULT_BASE_SALARIES["기사"])
    return int(round(annual / ANNUAL_WORKING_DAYS))


def _resolve_billing_material_key(method: str, detail: Mapping[str, Any]) -> tuple[str, str] | None:
    """Map a single ndt_results row to (billing_material_suffix, work_time) or None."""
    spec = _clean_str(detail.get("규격", ""))
    shift = _clean_str(detail.get("근무구분", ""))
    if not shift:
        shift = "야간" if spec.endswith("야간") else "주간"
    work_time = "야간" if shift == "야간" else "일반"

    if method == "RT":
        match = re.search(r'[X×*]\s*(6|12)\s*["”″]?', spec, re.I)
        if match:
            return (f'3 1/3 x {match.group(1)}"', work_time)
        size_m = re.search(r"\d+", _clean_str(detail.get("관경", "")))
        if size_m:
            size_v = int(size_m.group())
            return ('3 1/3 x 6"' if size_v <= 80 else '3 1/3 x 12"', work_time)
        return ('3 1/3 x 12"', work_time)

    if method in ("PAUT", "UT"):
        size_m = re.search(r"\d+", _clean_str(detail.get("관경", "")))
        if not size_m:
            return None
        size = int(size_m.group())
        if size >= 300:
            return ("300A 이상", work_time)
        if size == 250:
            return ("250A", work_time)
        if size == 200:
            return ("200A", work_time)
        if 125 <= size <= 150:
            return ("150A-125A", work_time)
        if size <= 100:
            return ("100A 이하", work_time)
        return None

    if method in ("MT", "PT"):
        return (method, work_time)

    return None


def compute_work_log_daily_revenue(
    history: Mapping[str, Any] | None,
    *,
    material_costs: Mapping[str, Any],
    labor_costs: Mapping[str, Any],
    overhead_rate: float = 1.10,
    technical_fee_rate: float = 0.20,
    location: str = "열배관",
    process_details: dict | None = None,
    billing_rates: dict | None = None,
) -> dict[str, int]:
    """Compute supervisor-log expected supply amount (KRW, VAT excluded) keyed by YYYY-MM-DD."""
    if not history or not isinstance(history, Mapping):
        return {}

    safe_history = corrected_rt_history(dict(history))
    daily_revenue: dict[str, int] = {}

    for day in sorted(safe_history):
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", str(day)):
            continue
        day_data = safe_history.get(day)
        if not isinstance(day_data, Mapping):
            continue

        grouped_qty: dict[tuple[str, str, str], float] = defaultdict(float)
        quantities = defaultdict(float)
        billed = defaultdict(float)
        issues = set()
        for detail in day_data.get("ndt_results", []) or []:
            if not isinstance(detail, Mapping):
                continue
            method = _clean_str(detail.get("검사방법", "")).upper()
            if method not in ("PAUT", "RT", "MT", "PT", "UT"):
                continue
            qty = float(rt_counts(detail)[0]) if method == "RT" else _to_float(detail.get(method, 0))
            if qty <= 0:
                continue
            quantities[method] += qty
            resolved = _resolve_billing_material_key("PAUT" if method == "UT" else method, detail)
            if resolved is None:
                issues.add(f"{method} 규격 미확인")
                continue
            mat_suffix, work_time = resolved
            eff_method = "PAUT" if method == "UT" else method
            grouped_qty[(eff_method, mat_suffix, work_time)] += qty
            billed[(eff_method, mat_suffix, work_time, method)] += qty

        if not quantities:
            continue

        day_total = 0
        priced = set()
        for (eff_method, mat_suffix, work_time), qty in grouped_qty.items():
            res = calculate_billing(
                quantity=round(qty, 4),
                adjusted_quantity=round(qty, 4),
                material_key=f"{eff_method}_{mat_suffix}",
                ndt_type=eff_method,
                location=location,
                work_time=work_time,
                material_costs=material_costs,
                labor_costs=labor_costs,
                overhead_rate=overhead_rate,
                technical_fee_rate=technical_fee_rate,
            )
            day_total += int(res["subtotal"])
            if billing_rates is not None:
                billing_rates[day, eff_method, mat_suffix, work_time] = res["unit_price"]
            if res["unit_price"] > 0:
                priced.add((eff_method, mat_suffix, work_time))
            if process_details is not None:
                units = resolve_unit_costs(f"{eff_method}_{mat_suffix}", eff_method, location, work_time, material_costs, labor_costs)
                for unit, label in zip(units, ("자재비", "노무비")):
                    if int(float(unit or 0)) <= 0:
                        issues.add(f"{eff_method} {work_time} {label} 단가 누락·0원")
        if process_details is not None:
            reflected = dict.fromkeys(quantities, 0.0)
            for (method, suffix, shift, original), amount in billed.items():
                if (method, suffix, shift) in priced:
                    reflected[original] += amount
                else:
                    issues.add(f"{original} {shift} 단가 0원")
            process_details[day] = (dict(quantities), reflected, sorted(issues))
        daily_revenue[str(day)] = day_total

    return daily_revenue


def _extract_history_activity_by_day(
    history: Mapping[str, Any] | None,
) -> dict[str, dict[str, Any]]:
    """Extract authoritative quantity & equipment activity from supervisor work-log (`감독일보`)."""
    if not history or not isinstance(history, Mapping):
        return {}

    safe_history = corrected_rt_history(dict(history))
    activity: dict[str, dict[str, Any]] = {}

    for day, day_data in safe_history.items():
        day_s = str(day)
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", day_s) or not isinstance(day_data, Mapping):
            continue

        equip_data = day_data.get("equip_data")
        eq_today = (
            {k: _to_float((v or {}).get("금일", 0)) for k, v in equip_data.items() if isinstance(v, Mapping)}
            if isinstance(equip_data, Mapping)
            else {}
        )

        has_paut = eq_today.get("PAUT장비", 0) > 0
        has_paut_scanner = eq_today.get("PAUT스캐너", 0) > 0
        has_cobra = False
        has_large_paut = False
        has_mt = eq_today.get("MT장비", 0) > 0
        has_rt_equip = eq_today.get("RT장비", 0) > 0
        rt_films = 0.0
        has_any_ndt = False

        for detail in day_data.get("ndt_results", []) or []:
            if not isinstance(detail, Mapping):
                continue
            method = _clean_str(detail.get("검사방법", "")).upper()
            if method in ("PAUT", "UT"):
                qty = _to_float(detail.get(method, detail.get("PAUT", 0)))
                if qty > 0:
                    has_any_ndt = True
                    has_paut = True
                    size_m = re.search(r"\d+", _clean_str(detail.get("관경", "")))
                    if size_m:
                        if int(size_m.group()) <= 100:
                            has_cobra = True
                        else:
                            has_large_paut = True
            elif method == "MT":
                if _to_float(detail.get("MT", 0)) > 0:
                    has_any_ndt = True
                    has_mt = True
            elif method == "PT":
                if _to_float(detail.get("PT", 0)) > 0:
                    has_any_ndt = True
            elif method == "RT":
                films = float(rt_counts(detail)[0])
                if films > 0:
                    has_any_ndt = True
                    rt_films += films

        has_manual_scanner = has_paut_scanner and (has_large_paut or not has_cobra)

        if any((has_paut, has_manual_scanner, has_cobra, has_mt, has_rt_equip, rt_films > 0, has_any_ndt)):
            activity[day_s] = {
                "has_paut": has_paut,
                "has_manual_scanner": has_manual_scanner,
                "has_cobra": has_cobra,
                "has_mt": has_mt,
                "has_rt_equip": has_rt_equip,
                "rt_films": rt_films,
                "has_any_ndt": has_any_ndt,
            }

    return activity


def _new_day_bucket() -> dict[str, Any]:
    return {
        "workers": set(),
        "regular_labor": 0,
        "wages": {},
        "ot_cost": 0,
        "material_items": {},
        "supervisor_rt_films": 0.0,
        "has_outsource_rt_flag": False,
        "travel_meal_cost": 0,
        "vehicles": set(),
        "has_paut": False,
        "has_manual_scanner": False,
        "has_cobra": False,
        "has_mt": False,
        "has_inhouse_rt": False,
        "has_work_activity": False,
    }


def compute_daily_costs_from_inputs(
    daily_usage_df: pd.DataFrame | None,
    materials_df: pd.DataFrame | None = None,
    base_salaries: Mapping[str, Any] | None = None,
    *,
    history: Mapping[str, Any] | None = None,
    budget_df: pd.DataFrame | None = None,
    settings_df: pd.DataFrame | None = None,
    vehicles: Sequence[str] | None = None,
) -> dict[str, dict[str, Any]]:
    """Aggregate field input costs from `일일일보` combined with `감독일보` RT/method quantities."""
    rates = resolve_execution_budget_rates(budget_df=budget_df, settings_df=settings_df)
    hist_activity = _extract_history_activity_by_day(history)

    mat_cost_map: dict[str, float] = {}
    mat_name_map: dict[str, str] = {}
    if materials_df is not None and not materials_df.empty and "MaterialID" in materials_df.columns:
        for _, mrow in materials_df.iterrows():
            mid = _clean_str(mrow.get("MaterialID"))
            if mid:
                mat_cost_map[mid] = _to_float(mrow.get("원가", 0))
                mat_name_map[mid] = _clean_str(mrow.get("품목명", ""))

    vehicle_map = {
        str(v).split("(")[0].strip(): str(v).strip()
        for v in (vehicles or ())
        if str(v).strip()
    }

    salaries = base_salaries or DEFAULT_BASE_SALARIES
    by_day: dict[str, dict[str, Any]] = {}
    seen_workers_by_day: dict[str, set[str]] = defaultdict(set)
    seen_ot_signatures: set[tuple[Any, ...]] = set()
    seen_expense_entries: set[str] = set()
    seen_chem_signatures: set[tuple[Any, ...]] = set()

    if daily_usage_df is not None and not daily_usage_df.empty:
        for idx, row in daily_usage_df.iterrows():
            raw_date = _clean_str(row.get("Date", row.get("날짜", "")))
            day = raw_date.split(" ")[0][:10]
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", day):
                continue

            bucket = by_day.setdefault(day, _new_day_bucket())
            mid = _clean_str(row.get("MaterialID", ""))
            is_vehicle_only_row = (mid == "차량점검") or (_clean_str(row.get("User", "")) == "차량점검")

            # 1. Workers & deduplicated daily regular wage (일일일보 기준)
            worker_time_pairs: list[tuple[str, str]] = []
            if not is_vehicle_only_row:
                for i in range(1, 11):
                    ukey = "User" if i == 1 else f"User{i}"
                    tkey = "WorkTime" if i == 1 else f"WorkTime{i}"
                    wname = _clean_str(row.get(ukey, ""))
                    if not wname or wname == "차량점검":
                        continue
                    wtime = _clean_str(row.get(tkey, ""))
                    worker_time_pairs.append((wname, wtime))
                    clean_person = re.sub(r"^\((주간|야간|휴일)\)\s*", "", wname).strip()
                    if clean_person and clean_person != "차량점검" and clean_person not in seen_workers_by_day[day]:
                        seen_workers_by_day[day].add(clean_person)
                        bucket["workers"].add(clean_person)
                        wage = daily_regular_wage(clean_person, salaries)
                        bucket["wages"][clean_person] = wage
                        bucket["regular_labor"] += wage
                if worker_time_pairs:
                    bucket["has_work_activity"] = True

            # 2. Deduplicated OT allowance (일일일보 기준)
            site_name = _clean_str(row.get("Site", row.get("현장", "")))
            if not is_vehicle_only_row:
                ot_sig = (day, site_name, tuple(worker_time_pairs))
                if not worker_time_pairs or ot_sig not in seen_ot_signatures:
                    if worker_time_pairs:
                        seen_ot_signatures.add(ot_sig)
                    row_ot = sum(
                        _parse_ot_amount(row.get("OT" if i == 1 else f"OT{i}", 0))
                        for i in range(1, 11)
                    )
                    bucket["ot_cost"] += row_ot

            # 3. Vehicle tracking (일일일보 차량번호 -> 차량유지비 & 탑차/스타렉스 감가상각)
            raw_v_no = _clean_str(row.get("차량번호", ""))
            if raw_v_no:
                for v_part in raw_v_no.replace("||", ",").split(","):
                    v_token = v_part.strip()
                    if not v_token:
                        continue
                    base_no = v_token.split("(")[0].strip()
                    resolved_v = vehicle_map.get(v_token, vehicle_map.get(base_no, v_token))
                    bucket["vehicles"].add(resolved_v)

            # 4. Equipment & auxiliary scanner metadata from 일일일보 (수량은 감독일보 기준)
            method = _clean_str(row.get("검사방법", "")).upper()
            equip_name = _clean_str(row.get("장비명", "")).upper()
            aux_name = _clean_str(row.get("보조장비", "")).upper()
            m_name = mat_name_map.get(mid, mid).upper() if mid != "차량점검" else ""
            note_text = _clean_str(row.get("Note", row.get("비고", ""))).upper()
            cond1 = _clean_str(row.get("조건1", "")).upper()
            pipe_text = _clean_str(row.get("관경(Inch)", row.get("관경", ""))).upper()

            if method or equip_name:
                bucket["has_work_activity"] = True

            is_paut = ("PAUT" in method) or ("PAUT" in equip_name) or ("PAUT" in m_name)
            is_mt = (
                ("MT" in method)
                or ("MT" in equip_name and "PAUT" not in equip_name)
                or ("YOKE" in equip_name)
                or ("YOKE" in m_name)
            )
            if is_paut:
                bucket["has_paut"] = True
                combined_clean = f"{equip_name}|{aux_name}|{m_name}|{mid.upper()}|{note_text}".replace(" ", "")
                cond_clean = cond1.replace(" ", "")
                size_m = re.search(r"\d+", pipe_text)
                is_small_pipe = ("100A이하" in cond_clean) or (
                    bool(size_m) and "A" in pipe_text and int(size_m.group()) <= 100
                )
                is_cobra = ("COBRA" in combined_clean) or ("SCANNER(COBRA)" in combined_clean) or is_small_pipe
                is_manual = (("SCANNER" in combined_clean) or ("JIREH" in combined_clean)) and not is_cobra
                if is_cobra:
                    bucket["has_cobra"] = True
                if is_manual:
                    bucket["has_manual_scanner"] = True
            if is_mt:
                bucket["has_mt"] = True
            if "RT" in method and not worker_time_pairs:
                bucket["has_outsource_rt_flag"] = True

            # 5. Non-RT consumable materials from 일일일보 (MT/PT 약품 & 일반 소모자재)
            #    (RT 필름·현상액은 감독일보 확정 촬영 매수 기준으로 아래에서 일괄 계산)
            if not is_vehicle_only_row:
                cleaner_q = max(_to_float(row.get("NDT_세척제", 0)), _to_float(row.get("세척제", 0)))
                penetrant_q = (
                    max(_to_float(row.get("NDT_침투제", 0)), _to_float(row.get("침투제", 0)))
                    + _to_float(row.get("NDT_형광침투제", 0))
                )
                developer_q = max(_to_float(row.get("NDT_현상제", 0)), _to_float(row.get("현상제", 0)))
                white_q = max(_to_float(row.get("NDT_백색페인트", 0)), _to_float(row.get("백색페인트", 0)))
                black_q = (
                    max(_to_float(row.get("NDT_흑색자분", 0)), _to_float(row.get("흑색자분", 0)))
                    + _to_float(row.get("NDT_형광자분", 0))
                )
                chem_tuple = (cleaner_q, penetrant_q, developer_q, white_q, black_q)
                if any(q > 0 for q in chem_tuple):
                    chem_sig = (day, site_name, method, _clean_str(row.get("Usage", "")), chem_tuple)
                    if chem_sig not in seen_chem_signatures:
                        seen_chem_signatures.add(chem_sig)
                        for name, qty, key in (
                            ("세척제", cleaner_q, "pt_cleaner"),
                            ("침투제(형광 포함)", penetrant_q, "pt_penetrant"),
                            ("현상제", developer_q, "pt_developer"),
                            ("백색페인트", white_q, "mt_white_paint"),
                            ("자분(흑색·형광)", black_q, "mt_black_powder"),
                        ):
                            if qty:
                                item = (method, name, rates[key], 1)
                                items = bucket["material_items"]
                                items[item] = items.get(item, 0) + qty
                        bucket["has_work_activity"] = True

                usage = _to_float(row.get("Usage", 0))
                if "RT" not in method and mid and usage > 0:
                    unit_cost = mat_cost_map.get(mid, 0.0)
                    if unit_cost > 0 or "글리세" in m_name:
                        item = (method, m_name or mid, unit_cost if unit_cost > 0 else rates["glycerin"], 1)
                        items = bucket["material_items"]
                        items[item] = items.get(item, 0) + usage
                        bucket["has_work_activity"] = True

            # 6. Travel + meal expenses (일일일보 기준, 중복 저장 방어)
            etime = _clean_str(row.get("EntryTime", ""))[:16]
            enote = _clean_str(row.get("Note", row.get("비고", "")))
            entry_uid = f"{day}|{site_name}|{etime}|{enote}" if (etime or enote) else f"{day}|row_{idx}"
            if entry_uid not in seen_expense_entries:
                seen_expense_entries.add(entry_uid)
                travel = _to_float(row.get("출장비", 0))
                meal = _to_float(row.get("일식", 0))
                bucket["travel_meal_cost"] += int(round(travel + meal))

    # Merge authoritative quantities & equipment flags from 감독일보 (`history`)
    for day, hact in hist_activity.items():
        bucket = by_day.setdefault(day, _new_day_bucket())
        if hact["has_any_ndt"]:
            bucket["has_work_activity"] = True
        if hact["has_paut"]:
            bucket["has_paut"] = True
        if hact["has_cobra"]:
            bucket["has_cobra"] = True
        if hact["has_manual_scanner"]:
            bucket["has_manual_scanner"] = True
        if hact["has_mt"]:
            bucket["has_mt"] = True
        if hact["rt_films"] > 0:
            bucket["supervisor_rt_films"] = hact["rt_films"]
            bucket["has_inhouse_rt"] = True
        elif hact["has_rt_equip"]:
            bucket["has_inhouse_rt"] = True

    # Finalize integer KRW totals per day
    finalized: dict[str, dict[str, Any]] = {}
    source_days = 0
    for day in sorted(by_day):
        b = by_day[day]
        rt_films = float(b["supervisor_rt_films"])
        is_outsource_rt_day = bool(rt_films > 0 and b["has_outsource_rt_flag"] and not b["workers"])

        items = b["material_items"]
        if rt_films > 0 and not is_outsource_rt_day:
            for name, key, sheets in (
                ("필름", "rt_film", 1),
                ("현상액", "rt_developer_chem", 250),
                ("정착액", "rt_fixer_chem", 250),
                ("수적방지액", "rt_anti_drop", 500),
            ):
                items["감독일보 RT", name, rates[key], sheets] = rt_films

        material_details = [
            (source, name, qty, divisor, price, qty / divisor * price)
            for (source, name, price, divisor), qty in items.items()
        ]
        material_cost = int(round(sum(detail[-1] for detail in material_details)))

        unique_vehicles = b["vehicles"]
        vehicle_count = len(unique_vehicles)
        starex_count = sum(1 for v in unique_vehicles if "스타렉스" in v)
        toptruck_count = sum(1 for v in unique_vehicles if "탑차" in v)

        vehicle_maint_cost = int(round(vehicle_count * rates["vehicle_maint_daily"]))
        is_active_day = bool(b["has_work_activity"] or b["workers"] or vehicle_count > 0)
        site_consumables_cost = (
            int(round(rates["consumables_daily"] + rates["welfare_daily"])) if is_active_day else 0
        )
        isotope_cost = 0
        if b["has_inhouse_rt"] and not is_outsource_rt_day:
            # Keep the fractional won until the cumulative usage amount is rounded.
            rate = rates["isotope_daily"]
            isotope_cost = round((source_days + 1) * rate) - round(source_days * rate)
            source_days += 1
        insurance_cost = int(round((b["regular_labor"] + b["ot_cost"]) * INSURANCE_RATE))
        outsource_cost = (
            int(round(rt_films * rates["outsource_rt_per_film"])) if is_outsource_rt_day else 0
        )

        travel_meal_cost = int(b["travel_meal_cost"])
        expense_cost = (
            travel_meal_cost
            + vehicle_maint_cost
            + site_consumables_cost
            + insurance_cost
            + outsource_cost
        )

        equipment = []
        if b["has_paut"]:
            equipment.append(("PAUT", 1, rates["dep_paut"]))
            if b["has_cobra"]:
                equipment.append(("코브라 스캐너", 1, rates["dep_scanner_cobra"]))
            if b["has_manual_scanner"]:
                equipment.append(("수동 스캐너", 1, rates["dep_scanner_manual"]))
        if b["has_mt"]:
            equipment.append(("MT 요크", 1, rates["dep_yoke"]))
        if toptruck_count > 0:
            equipment.append(("탑차", toptruck_count, rates["dep_toptruck"]))
        if starex_count > 0:
            equipment.append(("스타렉스", starex_count, rates["dep_starex"]))
        dep_total = sum(count * rate for _, count, rate in equipment)
        depreciation_cost = int(round(dep_total)) + isotope_cost
        if isotope_cost:
            equipment.append(("Se-75", 1, isotope_cost))

        finalized[day] = {
            "workers": b["workers"],
            "vehicles": unique_vehicles,
            "regular_labor": int(b["regular_labor"]),
            "wages": b["wages"],
            "equipment": equipment,
            "ot_cost": int(b["ot_cost"]),
            "material_cost": material_cost,
            "rt_film_count": int(round(rt_films)),
            "material_details": material_details,
            "travel_meal_cost": travel_meal_cost,
            "vehicle_maint_cost": vehicle_maint_cost,
            "site_consumables_cost": site_consumables_cost,
            "isotope_cost": isotope_cost,
            "insurance_cost": insurance_cost,
            "outsource_cost": outsource_cost,
            "expense_cost": expense_cost,
            "depreciation_cost": depreciation_cost,
            "is_active_day": is_active_day,
        }

    return finalized


def build_pnl_report(
    *,
    history: Mapping[str, Any] | None,
    daily_usage_df: pd.DataFrame | None,
    materials_df: pd.DataFrame | None,
    billing_config: Mapping[str, Any],
    base_salaries: Mapping[str, Any] | None = None,
    expected_quantities: Mapping[str, str] | None = None,
    budget_df: pd.DataFrame | None = None,
    settings_df: pd.DataFrame | None = None,
    vehicles: Sequence[str] | None = None,
    include_indirect: bool = False,
    include_unlogged_days: bool = False,
    target_ym: str = "전체",
    overhead_rate: float = 1.10,
    technical_fee_rate: float = 0.20,
) -> dict[str, Any]:
    """Build P&L rows (100% 감독일보 quantity + 일일일보 cost), KPI summary, and quota alerts."""
    material_costs = billing_config.get("MATERIAL_COST", {})
    labor_costs = billing_config.get("LABOR_COST", {})

    process_details = {}
    billing_rates = {}
    work_log_rev = compute_work_log_daily_revenue(
        history,
        process_details=process_details,
        billing_rates=billing_rates,
        material_costs=material_costs,
        labor_costs=labor_costs,
        overhead_rate=overhead_rate,
        technical_fee_rate=technical_fee_rate,
    )
    cost_by_day = compute_daily_costs_from_inputs(
        daily_usage_df,
        materials_df=materials_df,
        base_salaries=base_salaries,
        history=history,
        budget_df=budget_df,
        settings_df=settings_df,
        vehicles=vehicles,
    )

    confirmed_days = set(work_log_rev.keys())
    unlogged_cost_days = sorted(
        d for d, c in cost_by_day.items()
        if d not in confirmed_days and c.get("is_active_day")
    )

    candidate_days = (
        sorted(confirmed_days | set(unlogged_cost_days))
        if include_unlogged_days
        else sorted(confirmed_days)
    )
    available_months = sorted(
        {d[:7] for d in (confirmed_days | (set(unlogged_cost_days) if include_unlogged_days else set()))},
        reverse=True,
    )

    filtered_days = [
        d for d in candidate_days
        if (not target_ym or target_ym == "전체" or d.startswith(target_ym))
    ]
    filtered_unlogged_days = [
        d for d in unlogged_cost_days
        if (not target_ym or target_ym == "전체" or d.startswith(target_ym))
    ]

    daily_rows: list[dict[str, Any]] = []
    tot_rev = 0
    tot_reg_labor = 0
    tot_ot = 0
    tot_mat = 0
    tot_exp = 0
    tot_ins = 0
    tot_dep = 0
    tot_direct = 0
    tot_indirect_potential = 0
    tot_indirect = 0

    unlogged_rows = []
    for day in sorted(set(filtered_days).union(filtered_unlogged_days)):
        cinfo = cost_by_day.get(day, {})
        is_confirmed = day in work_log_rev
        rev = int(work_log_rev.get(day, 0))
        rev_source = "감독일보" if is_confirmed else "감독미작성"

        reg_labor = int(cinfo.get("regular_labor", 0))
        ot_cost = int(cinfo.get("ot_cost", 0))
        mat_cost = int(cinfo.get("material_cost", 0))
        exp_cost = int(cinfo.get("expense_cost", 0))
        ins_cost = int(cinfo.get("insurance_cost", 0))
        dep_cost = int(cinfo.get("depreciation_cost", 0))
        outsource_cost = int(cinfo.get("outsource_cost", 0))
        worker_cnt = len(cinfo.get("workers", ()))

        direct_cost = reg_labor + ot_cost + mat_cost + exp_cost + dep_cost
        if rev == 0 and direct_cost == 0 and not is_confirmed:
            continue

        indirect_potential = int(round(max(0, direct_cost - outsource_cost) * INDIRECT_COST_RATE))
        indirect_cost = indirect_potential if include_indirect else 0
        total_cost = direct_cost + indirect_cost
        if not is_confirmed:
            unlogged_rows.append({
                "date": day, "worker_count": worker_cnt, "direct_cost": direct_cost,
                "indirect_cost": indirect_cost, "total_cost": total_cost,
            })
            if not include_unlogged_days:
                continue

        profit = rev - total_cost
        margin = profit / rev * 100.0 if rev > 0 else None

        tot_rev += rev
        tot_reg_labor += reg_labor
        tot_ot += ot_cost
        tot_mat += mat_cost
        tot_exp += exp_cost
        tot_ins += ins_cost
        tot_dep += dep_cost
        tot_direct += direct_cost
        tot_indirect_potential += indirect_potential
        tot_indirect += indirect_cost

        daily_rows.append({
            "date": day,
            "source": rev_source,
            "is_confirmed": is_confirmed,
            "worker_count": worker_cnt,
            "vehicle_count": len(cinfo.get("vehicles", ())),
            "rt_film_count": int(cinfo.get("rt_film_count", 0)),
            "material_details": cinfo.get("material_details", []),
            "revenue": rev,
            "regular_labor": reg_labor,
            "wages": cinfo.get("wages", {}),
            "equipment": cinfo.get("equipment", []),
            "ot_cost": ot_cost,
            "material_cost": mat_cost,
            "travel_meal_cost": int(cinfo.get("travel_meal_cost", 0)),
            "vehicle_maint_cost": int(cinfo.get("vehicle_maint_cost", 0)),
            "site_consumables_cost": int(cinfo.get("site_consumables_cost", 0)),
            "isotope_cost": int(cinfo.get("isotope_cost", 0)),
            "insurance_cost": ins_cost,
            "outsource_cost": outsource_cost,
            "expense_cost": exp_cost,
            "depreciation_cost": dep_cost,
            "direct_cost": direct_cost,
            "indirect_cost": indirect_cost,
            "indirect_potential": indirect_potential,
            "total_cost": total_cost,
            "profit": profit,
            "margin_pct": round(margin, 1) if margin is not None else None,
        })

        if day in process_details:
            quantities, reflected, issues = process_details[day]
            daily_rows[-1]["quantities"] = quantities
            daily_rows[-1]["billed_quantities"] = reflected
            daily_rows[-1]["pricing_issues"] = issues

    tot_cost = tot_direct + tot_indirect
    tot_profit = tot_rev - tot_cost
    tot_margin = tot_profit / tot_rev * 100.0 if tot_rev > 0 else None
    for row in daily_rows:
        row["provisional"] = not row["is_confirmed"] or bool(row.get("pricing_issues"))
    settled = [row for row in daily_rows if not row["provisional"]]
    settled_profit = sum(row["profit"] for row in settled)

    quota_alerts = compute_quota_alerts(
        billing_rates=billing_rates,
        history=history,
        expected_quantities=expected_quantities,
        up_to_ym=None if (not target_ym or target_ym == "전체") else target_ym,
    )

    confirmed_work_days = sum(1 for r in daily_rows if r.get("is_confirmed", True))
    confirmed_deficit_days = sum(
        1 for r in daily_rows if r.get("is_confirmed", True) and r["profit"] < 0
    )
    displayed_unlogged_days = sum(1 for r in daily_rows if not r.get("is_confirmed", True))

    return {
        "available_months": available_months,
        "daily_rows": daily_rows,
        "unlogged_days": filtered_unlogged_days,
        "unlogged_rows": unlogged_rows,
        "latest_activity": max(confirmed_days.union(unlogged_cost_days), default="—"),
        "summary": {
            "unlogged_cost": sum(row["total_cost"] for row in unlogged_rows),
            "overrun_revenue": sum(a["overrun_revenue"] for a in quota_alerts if not a["is_subtotal"]),
            "revenue": tot_rev,
            "regular_labor": tot_reg_labor,
            "ot_cost": tot_ot,
            "material_cost": tot_mat,
            "expense_cost": tot_exp,
            "insurance_cost": tot_ins,
            "depreciation_cost": tot_dep,
            "direct_cost": tot_direct,
            "indirect_cost": tot_indirect,
            "indirect_potential": tot_indirect_potential,
            "include_indirect": bool(include_indirect),
            "include_unlogged_days": bool(include_unlogged_days),
            "unlogged_day_count": len(filtered_unlogged_days),
            "displayed_unlogged_days": displayed_unlogged_days,
            "confirmed_work_days": confirmed_work_days,
            "total_cost": tot_cost,
            "profit": tot_profit,
            "margin_pct": round(tot_margin, 1) if tot_margin is not None else None,
            "settled_profit": settled_profit,
            "settled_days": len(settled),
            "provisional_profit": tot_profit - settled_profit,
            "work_days": len(daily_rows),
            "deficit_days": confirmed_deficit_days,
        },
        "quota_alerts": quota_alerts,
    }


def compute_quota_alerts(
    *,
    billing_rates: Mapping | None = None,
    history: Mapping[str, Any] | None,
    expected_quantities: Mapping[str, str] | None = None,
    up_to_ym: str | None = None,
) -> list[dict[str, Any]]:
    """Compare supervisor-log cumulative work volume against contract expected quantities."""
    exp_map = dict(DEFAULT_EXPECTED_QUANTITIES)
    if expected_quantities:
        for k, v in expected_quantities.items():
            if str(v or "").strip():
                exp_map[k] = str(v).strip()

    cum_by_key: dict[str, float] = defaultdict(float)
    period_excess = defaultdict(float)
    breakdown = defaultdict(list)
    amounts = defaultdict(int)
    missing = set()
    if history and isinstance(history, Mapping):
        safe_history = corrected_rt_history(dict(history))
        valid_days = sorted(
            d for d in safe_history
            if re.match(r"^\d{4}-\d{2}-\d{2}$", str(d))
            and (up_to_ym is None or str(d)[:7] <= up_to_ym)
        )
        for day in valid_days:
            daily_groups = defaultdict(float)
            day_data = safe_history.get(day) or {}
            for detail in day_data.get("ndt_results", []) or []:
                if not isinstance(detail, Mapping):
                    continue
                method = _clean_str(detail.get("검사방법", "")).upper()
                if method not in ("PAUT", "RT", "MT", "PT", "UT"):
                    continue
                qty = float(rt_counts(detail)[0]) if method == "RT" else _to_float(detail.get(method, 0))
                if qty <= 0:
                    continue
                eff_method = "PAUT" if method == "UT" else method
                resolved = _resolve_billing_material_key(eff_method, detail)
                if resolved is None:
                    continue
                mat_suffix, work_time = resolved
                is_night = work_time == "야간"
                if eff_method == "PAUT":
                    base_spec = {
                        "300A 이상": "300A이상",
                        "250A": "250A",
                        "200A": "200A",
                        "150A-125A": "150A~125A",
                        "100A 이하": "100A이하",
                    }.get(mat_suffix, "")
                    ref_key = f"PAUT_{base_spec}{'-야간' if is_night else ''}" if base_spec else ""
                elif eff_method == "RT":
                    base_spec = "80A이하" if '6"' in mat_suffix else "150A~100A"
                    ref_key = f"RT_{base_spec}{'-야간' if is_night else ''}"
                else:
                    ref_key = f"{eff_method}_{'전체(야간)' if is_night else '전체(주간)'}"
                if ref_key:
                    daily_groups[ref_key, eff_method, mat_suffix, work_time] += qty
            for (key, method, suffix, shift), quantity in daily_groups.items():
                limit = _to_float(exp_map.get(key, 0))
                before = round(cum_by_key[key], 4)
                cum_by_key[key] += quantity
                if up_to_ym and day[:7] != up_to_ym:
                    continue
                qty = round(quantity, 4)
                covered = min(qty, max(0, round(limit - before, 4)))
                excess = round(qty - covered, 4)
                if excess <= 0:
                    continue
                period_excess[key] += excess
                rate = (billing_rates or {}).get((day, method, suffix, shift), 0)
                if rate <= 0:
                    missing.add(key)
                # Allocate the billed subtotal so won truncation matches the daily report.
                amount = int(qty * rate) - int(covered * rate)
                amounts[key] += amount
                breakdown[key].append((day, before, qty, excess, rate, amount))

    cum_by_key["PAUT_소계"] = sum(
        v for k, v in cum_by_key.items() if k.startswith("PAUT_") and k != "PAUT_소계"
    )
    cum_by_key["RT_소계"] = sum(
        v for k, v in cum_by_key.items() if k.startswith("RT_") and k != "RT_소계"
    )

    alerts: list[dict[str, Any]] = []
    for method, spec in EXPECTED_QTY_ORDER:
        key = f"{method}_{spec}"
        exp_val = _to_float(exp_map.get(key, 0))
        cum_val = round(cum_by_key.get(key, 0.0), 4)
        rate = (cum_val / exp_val * 100.0) if exp_val > 0 else (100.0 if cum_val > 0 else 0.0)
        remaining = exp_val - cum_val

        if remaining < 0:
            level = "overrun"
            badge = "계약량 초과"
        elif remaining == 0 and cum_val > 0:
            level = "warning"
            badge = "계약량 도달"
        elif rate >= 80.0:
            level = "warning"
            badge = "주의 (80%↑)"
        else:
            level = "normal"
            badge = "정상"

        alerts.append({
            "key": key,
            "period_excess": round(period_excess[key], 4),
            "breakdown": breakdown[key],
            "overrun_revenue": amounts[key],
            "missing_rate": key in missing,
            "method": method,
            "spec": spec,
            "is_subtotal": spec == "소계",
            "expected": exp_val,
            "cumulative": cum_val,
            "remaining": round(remaining, 4),
            "rate_pct": round(rate, 1),
            "level": level,
            "badge": badge,
        })

    return alerts
