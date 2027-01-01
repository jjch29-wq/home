"""SMB execution budget calculations. No writes to operations or inventory."""
from collections import defaultdict
from calendar import monthrange
from datetime import date
import math
import re

import pandas as pd

from site_apps.central.src.inspection_batch import work_interval
from site_apps.central.src.services.client_contract_store import load_client_contract_store
from site_apps.central.src.services.smb_profit import cost_index, save_cost
from site_apps.central.src.services.smb_statement_exporter import _clean_str, _to_float, statement_amount


MODES = ("일 단위", "시간 기준", "업체별 시간 비율")
DEFAULT_RANKS = ("이사", "부장", "차장", "과장", "대리", "계장", "주임", "기사")
DEFAULT_BASE_SALARIES = {
    "이사": 58012500, "부장": 58012500, "차장": 50053500, "과장": 43228500,
    "대리": 39816000, "계장": 36403500, "주임": 32991000, "기사": 30712500,
}
DEFAULT_OT_RATES = {"연장근무": 4000, "야간근무": 5000, "휴일근무": 7500}
DEFAULT_MATERIAL_PRICES = (
    1500, 2300, 2000, 2350, 1800, 990, 100000, 16500, 16500, 2500, 10300000,
)
DEFAULT_FLUORESCENT_PRICE = 4000
DEFAULT_WORKER_RANK_MAP = {
    "주진철": "부장", "우명광": "대리", "김진환": "주임", "장승대": "계장",
    "김성렬": "주임", "박광복": "부장", "주영광": "과장", "이경재": "주임",
    "황조현": "주임", "김춘호": "차장", "박원준": "과장", "이봉주": "부장",
    "김성현": "대리",
}


def month_bounds(period):
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
        raise ValueError("작업월을 YYYY-MM 형식으로 입력하세요.")
    first = date.fromisoformat(period + "-01")
    return first, first.replace(day=monthrange(first.year, first.month)[1])


def company_names(frame):
    if frame is None or frame.empty:
        return pd.Series("", index=getattr(frame, "index", None), dtype=str)
    col_lookup = {str(c).strip().replace(" ", ""): c for c in frame.columns}
    result = pd.Series("", index=frame.index, dtype=str)
    for key in ("업체명", "시공사", "Company"):
        actual_col = col_lookup.get(key)
        if actual_col is not None:
            cand = frame[actual_col].map(_clean_str)
            result = result.where(result != "", cand)
    return result


def latest_record_info(frame):
    """Return (latest_company, latest_month 'YYYY-MM') from daily_usage_df."""
    if frame is None or frame.empty:
        return "", ""
    df = frame.copy()
    if "Date" not in df.columns and "날짜" in df.columns:
        df["Date"] = df["날짜"]
    dates = pd.to_datetime(df.get("Date", pd.NaT), errors="coerce")
    companies = company_names(df)
    valid = pd.DataFrame({"_dt": dates, "_co": companies})
    valid = valid[valid["_dt"].notna()].sort_values("_dt", ascending=False)
    if valid.empty:
        non_empty = [c for c in companies.tolist() if c and c != "전체"]
        return (non_empty[-1] if non_empty else ""), ""
    latest_month = valid.iloc[0]["_dt"].strftime("%Y-%m")
    with_co = valid[(valid["_co"] != "") & (valid["_co"] != "전체")]
    latest_company = with_co.iloc[0]["_co"] if not with_co.empty else ""
    return latest_company, latest_month


def collect_smb_companies(profile=None, daily_usage_df=None, budget_df=None, *, include_all_clients=False):
    """Collect sorted unique company names from daily records and saved budgets.

    By default, excludes untouched master clients from clients_contracts.json so
    the budget dropdown stays focused on companies with actual records or budgets.
    """
    names = set()
    if daily_usage_df is not None and not daily_usage_df.empty:
        for name in company_names(daily_usage_df).tolist():
            if name and name != "전체":
                names.add(name)
    if budget_df is not None and not budget_df.empty and "Site" in budget_df.columns:
        for raw in budget_df["Site"].tolist():
            name = _clean_str(raw)
            if name and name != "전체":
                names.add(name)
    if profile is not None:
        try:
            store = load_client_contract_store(profile, strict=False)
            for row in store.get("monthly_costs", []) or []:
                name = _clean_str(row.get("company"))
                if name and name != "전체":
                    names.add(name)
            if include_all_clients:
                for client in store.get("clients", []) or []:
                    name = _clean_str(client.get("name"))
                    if name and name != "전체":
                        names.add(name)
        except Exception:
            pass
    return sorted(names)


def collect_smb_months(profile=None, daily_usage_df=None, *, include_recent_months=12):
    """Collect sorted (newest-first) YYYY-MM options from records, saved costs, and recent months."""
    months = set()
    today = date.today()
    y, m = today.year, today.month
    for _ in range(max(1, int(include_recent_months))):
        months.add(f"{y:04d}-{m:02d}")
        m -= 1
        if m == 0:
            m = 12
            y -= 1
    if daily_usage_df is not None and not daily_usage_df.empty:
        date_col = "Date" if "Date" in daily_usage_df.columns else ("날짜" if "날짜" in daily_usage_df.columns else None)
        if date_col is not None:
            parsed = pd.to_datetime(daily_usage_df[date_col], errors="coerce").dropna()
            for dt in parsed:
                months.add(dt.strftime("%Y-%m"))
    if profile is not None:
        try:
            store = load_client_contract_store(profile, strict=False)
            for row in store.get("monthly_costs", []) or []:
                period = _clean_str(row.get("period"))
                if re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
                    months.add(period)
        except Exception:
            pass
    return sorted(months, reverse=True)


def filter_period_company(frame, start_date, end_date, company="전체"):
    """Filter daily usage by date range and optional SMB company.

    Returns (period_all_df, filtered_df, undated_count).
    period_all_df contains all companies in the date range so proportional
    labor allocation across multiple clients worked on the same day stays exact.
    """
    if frame is None or frame.empty:
        empty = pd.DataFrame()
        return empty, empty, 0
    df = frame.copy()
    if "Date" not in df.columns and "날짜" in df.columns:
        df["Date"] = df["날짜"]
    df["_date_ts"] = pd.to_datetime(df.get("Date", pd.NaT), errors="coerce").dt.normalize()
    undated = int(df["_date_ts"].isna().sum())
    start_ts = pd.Timestamp(start_date).normalize()
    end_ts = pd.Timestamp(end_date).normalize()
    period_all = df[df["_date_ts"].notna() & (df["_date_ts"] >= start_ts) & (df["_date_ts"] <= end_ts)].copy()
    target = _clean_str(company) or "전체"
    if target == "전체":
        return period_all, period_all.copy(), undated
    names = company_names(period_all)
    filtered = period_all[names == target].copy()
    return period_all, filtered, undated


def supply(row):
    values = [_to_float(row.get(k)) for k in ("검사량", "단가", "출장비", "일식", "검사비")]
    result = statement_amount(*values)
    if not math.isfinite(result):
        raise ValueError("월 마감 점검에서 금액을 확인하세요.")
    if result <= 0 and not _clean_str(row.get("검사방법")) and values[0] <= 0:
        return 0
    return round(result)


def aggregate_actual_revenue(frame):
    """Return total supply amount (won) across SMB daily rows."""
    if frame is None or frame.empty:
        return 0
    return int(sum(supply(row) for _, row in frame.iterrows()))


def worker_key(value):
    return re.sub(r"^\[?(이사|부장|차장|과장|대리|계장|주임|기사)\]?\s*", "", _clean_str(value)).strip()


def labor_weights(frame, mode, company):
    """Return worker-day equivalents. Repeated item lines share the same time."""
    if mode == MODES[0]:
        return {}
    if mode not in MODES:
        raise ValueError("노무비 산정 방식을 확인하세요.")
    spans = defaultdict(lambda: defaultdict(set))
    for (_, row), name in zip(frame.iterrows(), company_names(frame)):
        dt = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(dt):
            continue
        day = dt.date()
        for i in range(1, 11):
            suffix = "" if i == 1 else str(i)
            person = worker_key(row.get("User" + suffix))
            if person:
                key = (person, day)
                spans[key][name].add(_clean_str(row.get("WorkTime" + suffix)))
    weights = {}
    for key, clients in spans.items():
        if company != "전체" and company not in clients:
            continue
        hours = {}
        for name, fields in clients.items():
            intervals, durations = [], set()
            for field in fields:
                interval = work_interval(field)
                if interval:
                    intervals.append(interval)
                else:
                    m = re.fullmatch(r"(?:\([^)]*\)\s*)?(\d+(?:\.\d+)?)\s*(?:h|시간)?", field, re.I)
                    if m and 0 < float(m[1]) <= 24:
                        durations.add(float(m[1]))
            end = minutes = 0
            for start, stop in sorted(intervals):
                minutes += max(0, stop - max(start, end))
                end = max(end, stop)
            if (intervals and durations) or len(durations) > 1 or not (minutes or durations):
                raise ValueError(f"{key[1]} {name}의 근무시간을 확인하세요. 시간 구간을 입력하거나 일 단위를 선택하세요.")
            hours[name] = minutes / 60 if minutes else sum(durations)
        total = sum(hours.values())
        selected = total if company == "전체" else hours[company]
        weights[key] = selected / total if mode == MODES[2] else min(selected, 8) / 8
    return weights


def weighted_rank_days(period_all_df, filtered_df, mode, company, worker_rank_map=None):
    """Aggregate worker-day equivalents per rank using the selected allocation mode."""
    rank_map = dict(DEFAULT_WORKER_RANK_MAP)
    if worker_rank_map:
        rank_map.update(worker_rank_map)
    rank_pattern = re.compile(r"\[?(이사|부장|차장|과장|대리|계장|주임|기사)\]?\s*(.*)")

    weights = labor_weights(period_all_df, mode, company) if mode != MODES[0] else {}
    rank_worker_dates = {r: defaultdict(set) for r in DEFAULT_RANKS}

    for _, row in filtered_df.iterrows():
        dt = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(dt):
            continue
        day = dt.date()
        for i in range(1, 11):
            suffix = "" if i == 1 else str(i)
            raw_worker = _clean_str(row.get(f"User{suffix}"))
            if not raw_worker:
                continue
            match = rank_pattern.search(raw_worker)
            rank = None
            name_only = raw_worker
            if match and match.group(1) in DEFAULT_RANKS:
                rank = match.group(1)
                name_only = match.group(2).strip() or rank
            if not rank:
                clean_name = re.sub(r"\(.*?\)", "", raw_worker).strip()
                rank = rank_map.get(clean_name)
                name_only = clean_name
            if rank in rank_worker_dates:
                rank_worker_dates[rank][name_only].add(day)

    result = {r: {} for r in DEFAULT_RANKS}
    for rank, worker_days in rank_worker_dates.items():
        for name_only, days in worker_days.items():
            wkey = worker_key(name_only)
            if mode == MODES[0]:
                total_w = float(len(days))
            else:
                total_w = sum(float(weights.get((wkey, d), 0.0)) for d in days)
            if total_w > 0:
                result[rank][name_only] = total_w
    return result


def calculate(revenue, labor, material, expense, outsource):
    revenue = round(float(revenue or 0))
    labor = round(float(labor or 0))
    material = round(float(material or 0))
    expense = round(float(expense or 0))
    outsource = round(float(outsource or 0))
    direct = labor + material + expense + outsource
    indirect = round(max(0, direct - outsource) * 0.17)
    cost = direct + indirect
    profit = revenue - cost
    return dict(revenue=revenue, labor=labor, material=material, expense=expense, outsource=outsource,
                direct=direct, indirect=indirect, cost=cost, profit=profit,
                margin=profit * 100 / revenue if revenue else None)


def extract_vehicle_expense(expense_data, max_expense=None):
    """Extract vehicle maintenance + vehicle depreciation total (won) from ExpenseDetail dict."""
    if not isinstance(expense_data, dict):
        return 0
    total = 0.0
    for row in expense_data.get("site_expense", []) or []:
        cat = _clean_str(row.get("cat"))
        item = _clean_str(row.get("item") or row.get("cont"))
        if "차량" in cat or "차량" in item:
            qty = _to_float(row.get("qty"))
            price = _to_float(row.get("price"))
            ppl_raw = _clean_str(row.get("ppl"))
            ppl = 1.0 if (not ppl_raw or ppl_raw.upper() == "N/A") else _to_float(ppl_raw)
            total += max(0.0, ppl * qty * price)
    precise_rates = expense_data.get("_depreciation_precise_rates")
    for idx, row in enumerate(expense_data.get("depreciation", []) or []):
        item = _clean_str(row.get("item"))
        if any(k in item for k in ("스타렉스", "탑차", "차량")):
            qty = _to_float(row.get("qty"))
            days = _to_float(row.get("days"))
            row_rate = _to_float(row.get("rate"))
            rate = row_rate
            if isinstance(precise_rates, dict) and item in precise_rates and precise_rates[item] is not None:
                cand = _to_float(precise_rates[item])
                if row_rate == 0 or round(cand) == round(row_rate):
                    rate = cand
            elif isinstance(precise_rates, (list, tuple)) and idx < len(precise_rates) and precise_rates[idx] is not None:
                cand = _to_float(precise_rates[idx])
                if row_rate == 0 or round(cand) == round(row_rate):
                    rate = cand
            total += max(0.0, round(qty * days * rate))
    vehicle = round(total)
    if max_expense is not None:
        vehicle = min(vehicle, max(0, round(float(max_expense))))
    return max(0, vehicle)


def get_confirmed_cost(profile, period, company):
    """Look up an already confirmed monthly_costs entry for (period, company), or None."""
    if profile is None or getattr(profile, "site_type", "") != "smb_general":
        return None
    target = _clean_str(company)
    period_s = _clean_str(period)
    if not target or target == "전체" or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period_s):
        return None
    try:
        store = load_client_contract_store(profile, strict=False)
        record = cost_index(store).get((period_s, target))
    except Exception:
        return None
    if not record:
        return None
    split = {k: int(record.get(k, 0) or 0) for k in ("인건비", "자재비", "차량비", "기타비")}
    return {
        "period": period_s,
        "company": target,
        "split": split,
        "total": sum(split.values()),
        "memo": _clean_str(record.get("memo")),
    }


def estimate_monthly_cost(
    daily_usage_df,
    period,
    company,
    *,
    labor_mode=MODES[0],
    materials_df=None,
    base_salaries=None,
    vehicles=None,
):
    """Estimate SMB monthly actual cost using the exact same formula as 공사실행예산서."""
    from site_apps.central.src.services.ot_calculator import ot_breakdown

    first_d, last_d = month_bounds(period)
    target = _clean_str(company)
    if not target or target == "전체":
        raise ValueError("특정 시공사를 지정해야 원가를 산출할 수 있습니다.")

    period_all_df, df, _ = filter_period_company(daily_usage_df, first_d, last_d, target)
    if df.empty:
        actual = calculate(0, 0, 0, 0, 0)
        return {
            "period": period,
            "company": target,
            "actual": actual,
            "vehicle": 0,
            "split": cost_split(actual, 0),
            "labor_mode": labor_mode,
        }

    salaries = dict(DEFAULT_BASE_SALARIES)
    if isinstance(base_salaries, dict):
        for k, v in base_salaries.items():
            fv = _to_float(v)
            if fv > 0:
                salaries[k] = fv

    revenue = aggregate_actual_revenue(df)

    used_mode = labor_mode if labor_mode in MODES else MODES[0]
    try:
        rank_days = weighted_rank_days(period_all_df, df, used_mode, target)
    except ValueError:
        used_mode = MODES[0]
        rank_days = weighted_rank_days(period_all_df, df, used_mode, target)

    regular_labor = 0.0
    for rank, workers in rank_days.items():
        daily_rate = salaries.get(rank, 0.0) / 240.0
        regular_labor += sum(workers.values()) * daily_rate

    mat_id_name_map = {}
    if materials_df is not None and not materials_df.empty and "MaterialID" in materials_df.columns:
        if "품목명" in materials_df.columns:
            mat_id_name_map = materials_df.set_index("MaterialID")["품목명"].fillna("").to_dict()

    vehicle_map = {}
    for v in vehicles or []:
        vs = _clean_str(v)
        if vs:
            vehicle_map[vs.split("(")[0].strip()] = vs

    ot_hours = {"연장근무": 0.0, "야간근무": 0.0, "휴일근무": 0.0}
    processed_ot_signatures = set()
    processed_entry_ids = set()

    actual_dates = set()
    vehicle_dates_map = defaultdict(set)
    paut_dates = set()
    paut_manual_dates = set()
    paut_cobra_dates = set()
    mt_dates = set()
    rt_dates = set()

    material_usage_sums = [0.0] * 11
    fluorescent_usage = 0.0
    total_film_count = 0.0
    mat_map = {
        "세척": 0, "침투": 1, "현상": 2, "자분": 3, "흑색": 4,
        "필름": 5, "글리세": 6, "현상액": 7, "정착액": 8, "수적": 9,
    }

    def _first_pos(r, keys):
        for k in keys:
            v = _to_float(r.get(k))
            if v > 0:
                return v
        return 0.0

    for _, row in df.iterrows():
        date_val = re.sub(r"\s.*", "", _clean_str(row.get("Date")))
        dt = pd.to_datetime(date_val, errors="coerce")
        if pd.isna(dt):
            continue
        d_key = dt.date()
        actual_dates.add(d_key)

        raw_time = _clean_str(row.get("EntryTime"))
        e_time = raw_time[:16] if len(raw_time) > 16 else raw_time
        e_uid = f"{date_val}|{target}|{e_time}"
        is_new_entry = e_uid not in processed_entry_ids
        processed_entry_ids.add(e_uid)

        # Vehicle dates
        raw_v_no = _clean_str(row.get("차량번호"))
        if raw_v_no:
            for v_no in [v.strip() for v in raw_v_no.replace("||", ",").split(",") if v.strip()]:
                resolved_v = vehicle_map.get(v_no, v_no)
                vehicle_dates_map[resolved_v].add(d_key)

        # Equipment dates
        m_id_local = row.get("MaterialID", "")
        m_name_local = _clean_str(mat_id_name_map.get(m_id_local, m_id_local)).upper()
        method_val = _clean_str(row.get("검사방법")).upper()
        equip_name = _clean_str(row.get("장비명")).upper()
        aux_name = _clean_str(row.get("보조장비")).upper()

        if "PAUT" in method_val or "PAUT" in equip_name or "PAUT" in m_name_local:
            paut_dates.add(d_key)
            combined = f"{equip_name}|{aux_name}|{m_name_local}|{_clean_str(m_id_local).upper()}|{_clean_str(row.get('Note') or row.get('비고')).upper()}".replace(" ", "")
            cond_clean = _clean_str(row.get("조건1")).replace(" ", "").upper()
            is_cobra = "COBRA" in combined or "100A이하" in cond_clean
            is_manual = ("SCANNER" in combined or "JIREH" in combined) and not is_cobra
            if is_manual:
                paut_manual_dates.add(d_key)
            if is_cobra:
                paut_cobra_dates.add(d_key)
        if "MT" in method_val or "MT" in equip_name or "MT" in m_name_local or "YOKE" in equip_name or "YOKE" in m_name_local:
            mt_dates.add(d_key)
        if (
            "RT" in method_val or "RT" in equip_name or "RT" in m_name_local
            or "SE-75" in equip_name or "SE-175" in equip_name
            or "SE-75" in aux_name or "SE-175" in aux_name
        ):
            rt_dates.add(d_key)

        # OT hours
        for i in range(1, 11):
            suffix = "" if i == 1 else str(i)
            raw_worker = _clean_str(row.get(f"User{suffix}"))
            if not raw_worker:
                continue
            w_name = worker_key(raw_worker)
            wt_val = _clean_str(row.get(f"WorkTime{suffix}"))
            sig = (date_val, target, w_name, re.sub(r"\s+", "", wt_val).lower())
            if sig in processed_ot_signatures:
                continue
            if wt_val:
                processed_ot_signatures.add(sig)
            bd = ot_breakdown(wt_val, date_val, row.get(f"OT{suffix}", ""))
            for label, key in (("연장근무", "day"), ("야간근무", "night"), ("휴일근무", "holiday")):
                if bd[key] > 0:
                    ot_hours[label] += bd[key]

        # Materials
        if is_new_entry:
            usage = _to_float(row.get("Usage"))
            fluorescent_usage += _first_pos(row, ("NDT_형광자분", "형광자분"))
            if "RT" in method_val:
                film_qty = _first_pos(row, ("필름매수", "FilmCount", "Usage", "검사량"))
                total_film_count += film_qty
                material_usage_sums[5] += film_qty
            else:
                ndt_vals = [
                    _first_pos(row, ("NDT_세척제", "세척제", "NDT_세척액", "세척액")),
                    _first_pos(row, ("NDT_침투제", "침투제", "NDT_침투액", "침투액")),
                    _first_pos(row, ("NDT_현상제", "현상제", "NDT_현상액", "현상액")),
                    _first_pos(row, ("NDT_흑색자분", "NDT_자분", "흑색자분", "NDT_페인트")),
                    _first_pos(row, ("NDT_백색페인트", "백색페인트")),
                ]
                if any(v > 0 for v in ndt_vals):
                    for idx, v in enumerate(ndt_vals):
                        material_usage_sums[idx] += v
                elif usage > 0:
                    m_name = _clean_str(mat_id_name_map.get(m_id_local, ""))
                    if any(k in m_name for k in ("세척제", "세척", "청소")):
                        material_usage_sums[0] += usage
                    elif "침투" in m_name:
                        material_usage_sums[1] += usage
                    elif "현상" in m_name:
                        material_usage_sums[2] += usage
                    elif "자분" in m_name and "흑색" not in m_name:
                        material_usage_sums[3] += usage
                    elif "흑색" in m_name and "자분" in m_name:
                        material_usage_sums[4] += usage
                    elif "글리세" in m_name:
                        material_usage_sums[6] += usage
                    elif "정착" in m_name:
                        material_usage_sums[8] += usage
                    elif "수적" in m_name:
                        material_usage_sums[9] += usage
                    elif any(k in m_name.upper() for k in ("PENETRANT", "DEVELOPER", "CLEANER", "NABAKEM", "PT", "MT")):
                        matched = False
                        for kw, idx in mat_map.items():
                            if kw.lower() in m_name.lower():
                                material_usage_sums[idx] += usage
                                matched = True
                                break
                        if not matched:
                            material_usage_sums[0] += usage

    if total_film_count > 0:
        material_usage_sums[7] = total_film_count / 250.0
        material_usage_sums[8] = total_film_count / 250.0
        material_usage_sums[9] = total_film_count / 500.0
    material_usage_sums[10] = 1.0 if rt_dates else 0.0

    ot_labor = sum(ot_hours[k] * DEFAULT_OT_RATES[k] for k in DEFAULT_OT_RATES)
    labor_total = regular_labor + ot_labor
    material_total = (
        sum(q * p for q, p in zip(material_usage_sums, DEFAULT_MATERIAL_PRICES))
        + fluorescent_usage * DEFAULT_FLUORESCENT_PRICE
    )

    actual_days = len(actual_dates)
    total_vehicle_days = sum(len(ds) for ds in vehicle_dates_map.values())
    starex_days = sum(len(ds) for v, ds in vehicle_dates_map.items() if "스타렉스" in v)
    toptruck_days = sum(len(ds) for v, ds in vehicle_dates_map.items() if "탑차" in v)

    site_expense = (
        total_vehicle_days * 6667.0
        + actual_days * 3333.0
        + actual_days * 1667.0
        + len(rt_dates) * 35714.0
    )
    insurance = labor_total * 0.108644
    depreciation = (
        len(paut_dates) * (5333333.0 / 120.0)
        + len(paut_manual_dates) * (666667.0 / 120.0)
        + len(paut_cobra_dates) * (2000000.0 / 120.0)
        + len(mt_dates) * (2222.0 / 10.0)
        + toptruck_days * (500000.0 / 30.0)
        + starex_days * (2666667.0 / 160.0)
    )
    expense_total = site_expense + insurance + depreciation

    actual = calculate(revenue, labor_total, material_total, expense_total, 0)
    vehicle = min(
        actual["expense"],
        max(
            0,
            round(
                total_vehicle_days * 6667.0
                + round(starex_days * (2666667.0 / 160.0))
                + round(toptruck_days * (500000.0 / 30.0))
            ),
        ),
    )
    return {
        "period": period,
        "company": target,
        "actual": actual,
        "vehicle": vehicle,
        "split": cost_split(actual, vehicle),
        "labor_mode": used_mode,
    }


def build_dashboard_profit_view(
    daily_usage_df,
    profile,
    year="전체",
    month="전체",
    company="전체",
    *,
    include_estimated=True,
    labor_mode=MODES[0],
    materials_df=None,
    base_salaries=None,
    vehicles=None,
):
    """Build dashboard financial summaries, optionally filling unconfirmed rows with auto-estimated costs."""
    from site_apps.central.src.services.smb_profit import COSTS, analyze_period, period_records

    data, _ = period_records(daily_usage_df, year, month, company)
    store = load_client_contract_store(profile, strict=False)
    base_rows = analyze_period(data, store, year, month, company)

    enriched = []
    unconfirmed_items = []
    for r in base_rows:
        if r["cost"] is not None:
            enriched.append({
                "period": r["period"],
                "company": r["company"],
                "sales": r["sales"],
                "cost": r["cost"],
                "missing": 0,
                "unconfirmed": 0,
            })
            continue
        if include_estimated and r["company"]:
            est = estimate_monthly_cost(
                daily_usage_df,
                r["period"],
                r["company"],
                labor_mode=labor_mode,
                materials_df=materials_df,
                base_salaries=base_salaries,
                vehicles=vehicles,
            )
            unconfirmed_items.append(est)
            enriched.append({
                "period": r["period"],
                "company": r["company"],
                "sales": r["sales"],
                "cost": est["split"],
                "missing": 0,
                "unconfirmed": 1,
            })
        else:
            enriched.append({
                "period": r["period"],
                "company": r["company"],
                "sales": r["sales"],
                "cost": None,
                "missing": 1,
                "unconfirmed": 1,
            })

    def _agg(rows, group=None):
        groups = defaultdict(list)
        for row in rows:
            groups[row[group] if group else "합계"].append(row)
        out = []
        for label, subset in sorted(groups.items()):
            sales = sum(x["sales"] for x in subset)
            missing = sum(x["missing"] for x in subset)
            unconfirmed = sum(x["unconfirmed"] for x in subset)
            if missing:
                costs = None
                expense = None
                profit = None
                margin = None
            else:
                costs = {k: sum(int(x["cost"][k]) for x in subset) for k in COSTS}
                expense = sum(costs.values())
                profit = sales - expense
                margin = (profit * 100 / sales) if sales > 0 else None
            out.append({
                "label": label,
                "sales": sales,
                "missing": missing,
                "unconfirmed": unconfirmed,
                "cost": costs,
                "expense": expense,
                "profit": profit,
                "margin": margin,
            })
        return out

    totals = _agg(enriched)
    return {
        "total": totals[0] if totals else None,
        "companies": _agg(enriched, "company"),
        "months": _agg(enriched, "period"),
        "unconfirmed_items": unconfirmed_items,
    }


def cost_split(actual, vehicle):
    if vehicle < 0 or vehicle > actual["expense"]:
        raise ValueError("차량비와 실행 경비를 확인하세요.")
    return {"인건비": actual["labor"], "자재비": actual["material"], "차량비": vehicle,
            "기타비": actual["expense"] - vehicle + actual["outsource"] + actual["indirect"]}


def confirm_monthly_cost(profile, period, company, actual, vehicle, memo=""):
    """Confirm SMB budget actual cost into monthly_costs for profit & dashboard sync."""
    if profile is None or getattr(profile, "site_type", "") != "smb_general":
        raise ValueError("중소업체 프로필에서만 월 원가를 확정할 수 있습니다.")
    month_bounds(period)
    target = _clean_str(company)
    if not target or target == "전체":
        raise ValueError("특정 시공사를 선택한 뒤 월 원가를 확정하세요.")
    split = cost_split(actual, vehicle)
    store = load_client_contract_store(profile, strict=True)
    previous = cost_index(store).get((period, target))
    save_cost(profile, period, target, split, memo or "", previous)
    return {
        "period": period,
        "company": target,
        "split": split,
        "total_cost": actual["cost"],
        "profit": actual["profit"],
    }


def export_summary(path, scope, planned, actual, vehicle, details=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from site_apps.central.src.services.smb_output import save_new_workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "실행예산 비교"
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(["중소업체  |  실행예산 및 정산 검토"])
    ws.append(["시공사", scope[0]])
    ws.append(["기간", f"{scope[1]} ~ {scope[2]}"])
    ws.append(["노무비 기준", scope[3]])
    ws.append(["항목", "사전예산", "사후원가", "사전 − 사후"])
    for key, label in (("revenue", "계약 / 매출"), ("labor", "노무비"), ("material", "재료비"),
                       ("expense", "경비"), ("outsource", "외주비"), ("direct", "직접원가"),
                       ("indirect", "간접비 (외주 제외 17%)"), ("cost", "총원가"),
                       ("profit", "영업이익"), ("margin", "이익률")):
        p, a = planned[key], actual[key]
        if key == "margin":
            p, a = (v / 100 if v is not None else None for v in (p, a))
        ws.append([label, p, a, p - a if p is not None and a is not None else None])
    ws.append(["경비 중 차량유지비", None, vehicle, None])
    try:
        split = cost_split(actual, vehicle)
    except ValueError:
        split = None
    if split is not None:
        ws.append(["손익 연동 원가 배분 (확정 기준)", "인건비 / 자재비 / 차량비 / 기타비", actual["cost"], None])
        for label in ("인건비", "자재비", "차량비", "기타비"):
            ws.append([f"  · {label}", None, split[label], None])
    ws.append(["단위 원 · 매출은 공급가액 기준 · 출력만으로 월 원가가 확정되지 않습니다."])
    last_row = ws.max_row

    for col in "ABCD":
        ws.column_dimensions[col].width = 30 if col == "A" else 21
    for i, row in enumerate(ws.rows, 1):
        ws.row_dimensions[i].height = 24 if i != 1 else 30
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            cell.font = Font(name="맑은 고딕", size=10)
            if 5 <= i < last_row:
                cell.border = border
            if i == 1:
                cell.font = Font(name="맑은 고딕", size=13, color="FFFFFF", bold=True)
                cell.fill = PatternFill("solid", fgColor="174568")
            elif i in (5, 13, 14):
                cell.font = Font(name="맑은 고딕", size=10, color="FFFFFF", bold=True)
                cell.fill = PatternFill("solid", fgColor="174568" if i == 5 else "156257")
            elif i in (11, 17):
                cell.font = Font(name="맑은 고딕", size=10, bold=True)
                cell.fill = PatternFill("solid", fgColor="EEF2F7")
            if 6 <= i < last_row and cell.column > 1 and isinstance(cell.value, (int, float)):
                cell.number_format = '0.0%;[Red](0.0%)' if i == 15 else '#,##0;[Red](#,##0)'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif i == 5:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")

    for i in (1, 2, 3, 4, last_row):
        start = 1 if i in (1, last_row) else 2
        ws.merge_cells(start_row=i, end_row=i, start_column=start, end_column=4)
        ws.cell(i, start).alignment = Alignment(vertical="center", wrap_text=True)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.sheet_view.showGridLines = False

    if isinstance(details, dict):
        ws2 = wb.create_sheet("세부 원가 내역")
        ws2.append(["중소업체  |  사전·사후 세부 원가 내역"])
        ws2.append(["구분", "항목 / 직급", "규격 / 사양", "사전 수량(기간)", "사후 수량(기간)", "단가(원)"])
        p_lab = details.get("labor_planned") or {}
        a_lab = details.get("labor_actual") or {}
        for rank in list(dict.fromkeys([*p_lab.keys(), *a_lab.keys()])):
            pr = p_lab.get(rank) or {}
            ar = a_lab.get(rank) or {}
            p_desc = f"{pr.get('personnel', '')}명 × {pr.get('period', '')}" if pr.get('personnel') or pr.get('period') else ""
            a_desc = f"{ar.get('personnel', '')}명 × {ar.get('period', '')}" if ar.get('personnel') or ar.get('period') else ""
            if p_desc or a_desc:
                ws2.append(["노무비", rank, "", p_desc, a_desc, _to_float(ar.get("unit_price") or pr.get("unit_price"))])
        p_mat = details.get("material_planned") or []
        a_mat = details.get("material_actual") or []
        for idx in range(max(len(p_mat), len(a_mat))):
            pm = p_mat[idx] if idx < len(p_mat) else {}
            am = a_mat[idx] if idx < len(a_mat) else {}
            pq, aq = _to_float(pm.get("qty")), _to_float(am.get("qty"))
            if pq > 0 or aq > 0:
                ws2.append([
                    "재료비",
                    _clean_str(am.get("name") or pm.get("name")),
                    _clean_str(am.get("spec") or pm.get("spec")),
                    pq or None,
                    aq or None,
                    _to_float(am.get("price") or pm.get("price")),
                ])
        for sec, label in (("site_expense", "현장경비"), ("rental", "임차료"), ("outsource", "외주비"), ("depreciation", "감가상각")):
            p_rows = (details.get("expense_planned") or {}).get(sec) or []
            a_rows = (details.get("expense_actual") or {}).get(sec) or []
            for idx in range(max(len(p_rows), len(a_rows))):
                pr = p_rows[idx] if idx < len(p_rows) else {}
                ar = a_rows[idx] if idx < len(a_rows) else {}
                pq = _to_float(pr.get("qty") or pr.get("days") or pr.get("count"))
                aq = _to_float(ar.get("qty") or ar.get("days") or ar.get("count"))
                if pq > 0 or aq > 0:
                    ws2.append([
                        label,
                        _clean_str(ar.get("cat") or ar.get("item") or pr.get("cat") or pr.get("item")),
                        _clean_str(ar.get("item") or ar.get("spec") or ar.get("content") or pr.get("item") or pr.get("spec") or pr.get("content")),
                        pq or None,
                        aq or None,
                        _to_float(ar.get("price") or ar.get("rate") or pr.get("price") or pr.get("rate")),
                    ])
        ws2.merge_cells("A1:F1")
        for col, width in zip("ABCDEF", (14, 24, 24, 18, 18, 16)):
            ws2.column_dimensions[col].width = width
        for i, row in enumerate(ws2.rows, 1):
            ws2.row_dimensions[i].height = 22 if i > 1 else 28
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.font = Font(name="맑은 고딕", size=10, bold=(i <= 2), color="FFFFFF" if i <= 2 else "111827")
                if i <= 2:
                    cell.fill = PatternFill("solid", fgColor="174568")
                    cell.alignment = Alignment(horizontal="center" if i == 2 else "left", vertical="center")
                else:
                    cell.border = border
                    if cell.column >= 4 and isinstance(cell.value, (int, float)):
                        cell.number_format = '#,##0.##'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(vertical="center")
        ws2.sheet_properties.pageSetUpPr.fitToPage = True
        ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
        ws2.page_setup.orientation = "portrait"
        ws2.page_setup.fitToWidth = 1
        ws2.page_setup.fitToHeight = 0
        ws2.sheet_view.showGridLines = False

    save_new_workbook(wb, path)
