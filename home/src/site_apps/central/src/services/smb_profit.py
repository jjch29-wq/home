"""Monthly SMB contribution from statement supply amounts and confirmed costs."""
from collections import defaultdict
from datetime import date
from math import isfinite
import re

import pandas as pd

from site_apps.central.src.services.client_contract_store import (
    load_client_contract_store, save_client_contract_store,
)
from site_apps.central.src.services.smb_statement_exporter import _clean_str, build_statement_rows


COSTS = ("인건비", "자재비", "차량비", "기타비")


def money(value):
    raw = str(value).strip()
    if not re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)", raw):
        raise ValueError("원가는 원 단위 정수로 입력하세요. 지출이 없으면 0을 입력하세요.")
    return int(raw.replace(",", ""))


def cost_index(store):
    result = {}
    entries = store.get("monthly_costs", [])
    if not isinstance(entries, list):
        raise ValueError("월별 원가 목록 형식 오류")
    for row in entries:
        if not isinstance(row, dict):
            raise ValueError("월별 원가 자료 오류")
        company, period = row.get("company"), row.get("period")
        if (not isinstance(company, str) or not company.strip() or company != company.strip()
                or not isinstance(period, str) or not re.fullmatch(r"[0-9]{4}-(0[1-9]|1[0-2])", period)
                or not isinstance(row.get("memo", ""), str)
                or any(type(row.get(k)) is not int or row[k] < 0 for k in COSTS)):
            raise ValueError("저장된 업체명, 귀속월 또는 원가를 확인하세요.")
        if (period, company) in result:
            raise ValueError("동일 업체와 귀속월의 원가가 중복되었습니다.")
        result[period, company] = row
    return result


def save_cost(profile, period, company, values, memo, previous):
    if profile.site_type != "smb_general":
        raise ValueError("중소업체 전용입니다.")
    store = load_client_contract_store(profile, strict=True)
    index = cost_index(store)
    key = period, company
    if index.get(key) != previous:
        raise ValueError("다른 창에서 원가가 변경되었습니다. 새로고침 후 다시 입력하세요.")
    if values is None:
        index.pop(key, None)
    else:
        date.fromisoformat(f"{period}-01")
        index[key] = dict(period=period, company=company, memo=memo.strip(),
                          **{k: money(values.get(k)) for k in COSTS})
    store["monthly_costs"] = list(index.values())
    cost_index(store)
    save_client_contract_store(store, profile)


def period_records(frame, year, month, company):
    for val, high in ((year, 9999), (month, 12)):
        if val != "전체" and not (str(val).isdecimal() and 1 <= int(val) <= high):
            raise ValueError("연도와 월을 확인하세요.")
    undated = 0
    data = pd.DataFrame()
    if frame is not None and not frame.empty:
        data = frame.copy()
        if "업체명" not in data:
            data["업체명"] = data.get("Company", "")
        data["업체명"] = data["업체명"].map(_clean_str)
        if company != "전체":
            data = data[data["업체명"] == company]
        data["Date"] = pd.to_datetime(data.get("Date", pd.NaT), errors="coerce")
        undated = int(data["Date"].isna().sum())
        data = data.dropna(subset=["Date"])
        if year != "전체":
            data = data[data["Date"].dt.year == int(year)]
        if month != "전체":
            data = data[data["Date"].dt.month == int(month)]
        data = data.copy()
    return data, undated


def analyze(frame, store, year="전체", month="전체", company="전체"):
    data, undated = period_records(frame, year, month, company)
    return analyze_period(data, store, year, month, company), undated


def analyze_period(data, store, year, month, company):
    costs = cost_index(store)
    sales = defaultdict(int)
    if not data.empty:
        for key in ("검사량", "단가", "검사비", "출장비", "일식"):
            if not data.empty and key in data:
                raw = data[key].map(_clean_str)
                amounts = pd.to_numeric(raw.str.replace(",", "", regex=False), errors="coerce")
                if ((raw != "") & ~amounts.map(isfinite)).any():
                    raise ValueError(f"{key} 형식 오류가 있습니다. 월 마감 점검에서 원본을 확인하세요.")
        try:
            rows = build_statement_rows(data.assign(발주처=""))["rows"]
        except (OverflowError, ValueError) as exc:
            raise ValueError("월 마감 점검에서 잘못된 수량과 금액을 확인하세요.") from exc
        for row in rows:
            sales[row["date"][:7], row["company"]] += row["supply"]
    details = []
    for period, name in sorted(set(sales) | set(costs)):
        if company != "전체" and name != company:
            continue
        if year != "전체" and int(period[:4]) != int(year):
            continue
        if month != "전체" and int(period[5:]) != int(month):
            continue
        record = costs.get((period, name))
        details.append(dict(period=period, company=name, sales=sales.get((period, name), 0),
                            cost=record, missing=int(record is None)))
    return details


def summarize(rows, group=None):
    groups = defaultdict(list)
    for row in rows:
        groups[row[group] if group else "합계"].append(row)
    result = []
    for label, subset in sorted(groups.items()):
        revenue = sum(r["sales"] for r in subset)
        missing = sum(r["missing"] for r in subset)
        costs = None if missing else {k: sum(r["cost"][k] for r in subset) for k in COSTS}
        expense = sum(costs.values()) if costs is not None else None
        profit = revenue - expense if expense is not None else None
        margin = profit * 100 / revenue if revenue > 0 and profit is not None else None
        result.append(dict(label=label, sales=revenue, missing=missing, cost=costs,
                           expense=expense, profit=profit, margin=margin))
    return result
