"""Read historical rate candidates for one managed client."""
from collections import Counter
from datetime import date
from hashlib import sha256
from math import isfinite
import re
import unicodedata

from openpyxl import load_workbook


def _text(value):
    return " ".join(str(value or "").split())


def _client_key(value):
    name = unicodedata.normalize("NFKC", _text(value)).casefold()
    legal_marker = r"(?:\(\s*주\s*\)|주식회사)"
    name = re.sub(rf"^{legal_marker}\s*|\s*{legal_marker}$", "", name)
    return name.strip()


def _client_matches(left, right):
    """Match a managed client label to its work-history company label.

    Some managed labels intentionally omit the common ``제작소`` suffix used
    in the source ledger.  Only that whole suffix is optional; arbitrary
    substring matches remain disallowed so similarly named clients do not mix.
    """
    left_key = _client_key(left)
    right_key = _client_key(right)
    if not left_key or not right_key:
        return False
    if left_key == right_key:
        return True
    return left_key.removesuffix("제작소") == right_key.removesuffix("제작소")


_DIAMETER_BANDS = (
    ("UJOINT-D-LT200", "D200 미만", {"D200미만", "D150"}),
    ("UJOINT-D-200-299", "D200 이상 ~ D300 미만", {"D200", "D200~300", "D200~D300"}),
    ("UJOINT-D-GE300", "D300 이상", {"D300", "D300이상"}),
)


def recommend_diameter_rates(client_name, candidates):
    if _client_key(client_name) != "경성기공":
        return []
    relevant = [r for r in candidates if (r["item"].upper(), r["method"], r["unit"].upper())
                == ("U-JOINT", "MT", "EA")]
    def detail(row):
        return re.sub(r"\s+", "", row["detail"]).upper()

    recommendations = []
    for code, spec, evidence in _DIAMETER_BANDS:
        rows = [r for r in relevant if detail(r) in evidence]
        prices = {r["price"] for r in rows}
        count = sum(r["count"] for r in rows)
        if len(prices) != 1 or count < 2:
            continue
        recommendations.append({
            "code": code, "job": "", "item": "U-JOINT", "method": "MT",
            "spec": spec, "unit": "EA", "price": prices.pop(), "count": count,
            "latest": max(r["latest"] for r in rows),
            "detail": "추천 근거: " + ", ".join(sorted({r["detail"] for r in rows})),
            "recommended": True,
        })
    exceptions = [r for r in relevant if not detail(r) or detail(r) == "D300미만"
                  or "잘못작성" in detail(r)]
    if exceptions:
        notes = [f'{r["detail"] or "규격 없음"} · {r["price"]:,}원 ({r["count"]}건)'
                 for r in exceptions]
        for row in recommendations:
            row["detail"] += "\n별도 확인 기록: " + " / ".join(notes)
    return recommendations


def find_saved_diameter_prices(store, client_name, diameter, work_date):
    if _client_key(client_name) != "경성기공":
        return set()
    ids = {r["client_id"] for r in store["clients"]
           if _client_key(r.get("name")) == "경성기공"}
    band = _DIAMETER_BANDS[0 if diameter < 200 else 1 if diameter < 300 else 2]
    prices = set()
    for contract in store["contracts"]:
        if contract.get("client_id") not in ids or contract.get("contract_type") != "per_job":
            continue
        if ((contract.get("start_date") or "0000") > work_date
                or (contract.get("end_date") or "9999") < work_date):
            continue
        for row in contract.get("rate_items", []):
            if (row.get("code"), row.get("name"), row.get("method"), row.get("unit"), row.get("spec")) == (
                band[0], "U-JOINT", "MT", "EA", band[1],
            ) and (price := row.get("unit_price", 0)) > 0:
                prices.add(price)
    return prices


def read_work_history_rates(path, client_name):
    return read_work_history(path, client_name)[0]


def read_work_history_for_clients(path, clients):
    """Read one workbook once and group rate candidates by managed client id."""
    managed = []
    for client in clients:
        client_id = str(client.get("client_id") or "").strip()
        name = _text(client.get("name"))
        key = _client_key(name)
        if client_id and key:
            managed.append((client_id, name, key))
    if not managed:
        return {}

    exact_by_key = {}
    base_by_key = {}
    for entry in managed:
        exact_by_key.setdefault(entry[2], entry)
        base_key = entry[2].removesuffix("제작소")
        current = base_by_key.get(base_key)
        if current is None or len(entry[2]) > len(current[2]):
            base_by_key[base_key] = entry

    def match_client(source_name):
        source_key = _client_key(source_name)
        if not source_key:
            return None
        return exact_by_key.get(source_key) or base_by_key.get(source_key.removesuffix("제작소"))

    grouped = {
        client_id: {
            "client_id": client_id,
            "client_name": name,
            "candidates": {},
            "trip_fees": Counter(),
            "paid_rows_by_day": Counter(),
            "blank_trip_rows": 0,
        }
        for client_id, name, _key in managed
    }
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        found = False
        for sheet in workbook.worksheets:
            sheet.reset_dimensions()
            rows = sheet.iter_rows(values_only=True)
            headers = [_text(value) for value in next(rows, ())]
            fields = ("일자", "거래처", "공사명", "검사방법", "필름규격", "단위", "단가")
            if not all(field in headers for field in fields):
                continue
            found = True
            indices = [headers.index(field) for field in fields]
            item_index = headers.index("품명") if "품명" in headers else None
            detail_index = headers.index("검사내역") if "검사내역" in headers else None
            trip_index = headers.index("출장비") if "출장비" in headers else None
            used = indices + [idx for idx in (item_index, detail_index, trip_index) if idx is not None]
            for row in sheet.iter_rows(min_row=2, max_col=max(used) + 1, values_only=True):
                day, source_name, job, method, spec, unit, price = (row[index] for index in indices)
                matched = match_client(source_name)
                if not matched:
                    continue
                bucket = grouped[matched[0]]
                latest = day.strftime("%Y-%m-%d") if isinstance(day, date) else ""
                if trip_index is not None:
                    trip_fee = row[trip_index]
                    if trip_fee is None:
                        bucket["blank_trip_rows"] += 1
                    elif (type(trip_fee) in (int, float) and isfinite(trip_fee)
                          and trip_fee > 0 and int(trip_fee) == trip_fee):
                        bucket["trip_fees"][int(trip_fee)] += 1
                        if latest:
                            bucket["paid_rows_by_day"][latest] += 1
                job, method, spec, unit = map(_text, (job, method, spec, unit))
                if not method or not unit or type(price) not in (int, float):
                    continue
                if not isfinite(price) or price <= 0 or int(price) != price:
                    continue
                item = _text(row[item_index]) if item_index is not None else ""
                detail = str(row[detail_index] or "").strip() if detail_index is not None else ""
                key = (job, method.upper(), spec, unit, int(price), item, detail)
                count, prior = bucket["candidates"].get(key, (0, ""))
                bucket["candidates"][key] = (count + 1, max(prior, latest))
        if not found:
            raise ValueError("일자, 거래처, 공사명, 검사방법, 필름규격, 단위, 단가 열이 있는 시트를 찾지 못했습니다.")
    finally:
        workbook.close()

    results = {}
    for client_id, bucket in grouped.items():
        candidates = [
            {
                "code": "HIST-" + sha256(repr(key).encode("utf-8")).hexdigest()[:16],
                "job": key[0], "method": key[1], "spec": key[2], "unit": key[3],
                "price": key[4], "item": key[5], "detail": key[6],
                "count": count, "latest": latest,
            }
            for key, (count, latest) in sorted(bucket["candidates"].items())
        ]
        if not candidates and not bucket["trip_fees"]:
            continue
        results[client_id] = {
            "client_id": client_id,
            "client_name": bucket["client_name"],
            "candidates": candidates,
            "trip": {
                "fees": bucket["trip_fees"].most_common(),
                "blank_rows": bucket["blank_trip_rows"],
                "multiple_rows_days": sum(count > 1 for count in bucket["paid_rows_by_day"].values()),
            },
        }
    return results


def read_work_history(path, client_name):
    client = _client_key(client_name)
    if not client:
        raise ValueError("거래처 이름을 먼저 등록하세요.")
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    candidates = {}
    trip_fees = Counter()
    paid_rows_by_day = Counter()
    blank_trip_rows = 0
    try:
        found = False
        for sheet in workbook.worksheets:
            sheet.reset_dimensions()
            rows = sheet.iter_rows(values_only=True)
            headers = [_text(value) for value in next(rows, ())]
            fields = ("일자", "거래처", "공사명", "검사방법", "필름규격", "단위", "단가")
            if not all(field in headers for field in fields):
                continue
            found = True
            indices = [headers.index(field) for field in fields]
            item_index = headers.index("품명") if "품명" in headers else None
            detail_index = headers.index("검사내역") if "검사내역" in headers else None
            trip_index = headers.index("출장비") if "출장비" in headers else None
            used_indices = indices + [index for index in (item_index, detail_index, trip_index) if index is not None]
            for row in sheet.iter_rows(min_row=2, max_col=max(used_indices) + 1, values_only=True):
                day, name, job, method, spec, unit, price = (row[index] for index in indices)
                if not _client_matches(name, client):
                    continue
                latest = day.strftime("%Y-%m-%d") if isinstance(day, date) else ""
                if trip_index is not None:
                    trip_fee = row[trip_index]
                    if trip_fee is None:
                        blank_trip_rows += 1
                    elif (type(trip_fee) in (int, float) and isfinite(trip_fee)
                          and trip_fee > 0 and int(trip_fee) == trip_fee):
                        trip_fees[int(trip_fee)] += 1
                        if latest:
                            paid_rows_by_day[latest] += 1
                job, method, spec, unit = map(_text, (job, method, spec, unit))
                if not method or not unit or type(price) not in (int, float):
                    continue
                if not isfinite(price) or price <= 0 or int(price) != price:
                    continue
                item = _text(row[item_index]) if item_index is not None else ""
                detail = str(row[detail_index] or "").strip() if detail_index is not None else ""
                key = (job, method.upper(), spec, unit, int(price), item, detail)
                count, prior = candidates.get(key, (0, ""))
                candidates[key] = (count + 1, max(prior, latest))
        if not found:
            raise ValueError("일자, 거래처, 공사명, 검사방법, 필름규격, 단위, 단가 열이 있는 시트를 찾지 못했습니다.")
    finally:
        workbook.close()
    rates = [
        {
            "code": "HIST-" + sha256(repr(key).encode("utf-8")).hexdigest()[:16],
            "job": key[0], "method": key[1], "spec": key[2], "unit": key[3],
            "price": key[4], "item": key[5], "detail": key[6], "count": count, "latest": latest,
        }
        for key, (count, latest) in sorted(candidates.items())
    ]
    return rates, {
        "fees": trip_fees.most_common(),
        "blank_rows": blank_trip_rows,
        "multiple_rows_days": sum(count > 1 for count in paid_rows_by_day.values()),
    }
