"""Preview or register work-history rate recommendations for existing SMB clients."""
import argparse
from collections import Counter, defaultdict
from datetime import datetime
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "home" / "src"))
from site_apps.central.src.services.client_contract_store import get_client_contract_store_path
from site_apps.central.src.services.work_history_rates import _client_key, _text, recommend_diameter_rates
from site_apps.central.src.site_profile import load_site_profile


def collect(path, source_names):
    groups = defaultdict(Counter)
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        for sheet in workbook:
            sheet.reset_dimensions()
            header = next(sheet.iter_rows(values_only=True), ())
            fields = ("일자", "거래처", "공사명", "품명", "검사내역", "검사방법", "필름규격", "단위", "단가")
            if not all(name in header for name in fields):
                continue
            columns = [header.index(name) for name in fields]
            seen = set()
            for row in sheet.iter_rows(min_row=2, max_col=max(columns) + 1, values_only=True):
                day, company, job, item, detail, method, film, unit, price = (row[col] for col in columns)
                company, job, item, detail, method, film, unit = map(
                    _text, (company, job, item, detail, method, film, unit),
                )
                if (isinstance(day, datetime) and company and item and method and unit
                        and "잘못작성" not in "".join(detail.split()) and type(price) in (float, int)
                        and 0 < price < 10**12 and int(price) == price):
                    spec = " · ".join(filter(None, (detail, film)))
                    key = (_client_key(company), job, item, spec, method.upper(), unit.upper())
                    source_names.setdefault(key[0], company)
                    observation = (key, int(price), day.date())
                    if observation not in seen:
                        seen.add(observation)
                        groups[key][int(price)] += 1
    finally:
        workbook.close()
    return groups


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--review", type=Path)
    parser.add_argument("--match-spacing", action="store_true")
    args = parser.parse_args()
    path = Path(get_client_contract_store_path(load_site_profile("smb_general")))
    original = path.read_bytes()
    store = json.loads(original)
    clients = defaultdict(list)
    client_names = {}
    for client in store["clients"]:
        clients[_client_key(client["name"])].append(client["client_id"])
        client_names[client["client_id"]] = client["name"]
    items = defaultdict(list)
    evidence = []
    stats = Counter()
    source_clients = set()
    source_names = {}
    review = []
    compact_clients = defaultdict(set)
    for key, ids in clients.items():
        compact_clients[re.sub(r"\s+", "", key)].update(ids)
    for key, prices in collect(args.workbook, source_names).items():
        company, job, item, spec, method, unit = key
        source_clients.add(company)
        ids = clients[company]
        if not ids and args.match_spacing:
            ids = sorted(compact_clients[re.sub(r"\s+", "", company)])
        if len(ids) != 1:
            stats["unmatched_or_ambiguous_groups"] += 1
            continue
        if len(prices) != 1 or sum(prices.values()) < 2:
            stats["conflicting" if len(prices) > 1 else "single_observation"] += 1
            review.append({"업체": source_names[company], "공사": job, "품목": item,
                           "규격": spec, "방법": method, "단위": unit,
                           "단가별 작업일 수": dict(prices),
                           "상태": "복수 단가" if len(prices) > 1 else "단일 작업일 참고"})
        else:
            price = next(iter(prices))
            code = "HIST-" + sha256(repr(key).encode()).hexdigest()[:16]
            items[ids[0]].append({
                "code": code, "name": item, "method": method,
                "spec": " · ".join(filter(None, (job, spec))), "unit": unit,
                "unit_price": price, "contract_qty": 0,
            })
        if company == "경성기공":
            evidence.extend({"item": item, "method": method, "unit": unit, "detail": spec,
                             "price": price, "count": count, "latest": ""}
                            for price, count in prices.items())
    if len(clients["경성기공"]) == 1:
        for row in recommend_diameter_rates("경성기공", evidence):
            items[clients["경성기공"][0]].append({
                "code": row["code"], "name": row["item"], "method": row["method"],
                "spec": row["spec"], "unit": row["unit"], "unit_price": row["price"], "contract_qty": 0,
            })
    now = datetime.now()
    existing_ids = {row["contract_id"] for row in store["contracts"]}
    for client_id, rates in items.items():
        contract_id = f"HIST-RECOMMENDED-{client_id}"
        if contract_id in existing_ids:
            stats["already_registered"] += 1
            continue
        store["contracts"].append({
            "contract_id": contract_id, "client_id": client_id,
            "contract_name": f"{client_names[client_id]} - 작업내역 추천 단가", "contract_type": "per_job",
            "start_date": now.date().isoformat(), "end_date": "", "budget_amount": 0,
            "default_trip_fee": 0, "default_lump_sum": 0, "rate_items": rates,
            "note": f"{args.workbook.name} 기준. 동일 조건의 일치 단가 반복 이력 및 확인된 지름 구간.",
            "updated_at": now.isoformat(sep=" ", timespec="seconds"),
        })
        stats["contracts_to_add"] += 1
        stats["rates_to_add"] += len(rates)
    print(dict(stats), "source_clients", len(source_clients),
          "matched_clients", sum(len(clients[key]) == 1 for key in source_clients), flush=True)
    if args.review:
        pending_companies = []
        for key in sorted(source_clients):
            if len(clients[key]) == 1:
                continue
            matches = compact_clients[re.sub(r"\s+", "", key)]
            pending_companies.append({"엑셀 업체": source_names[key],
                                      "띄어쓰기 대조 후보": sorted(client_names[i] for i in matches)})
        with args.review.open("x", encoding="utf-8") as handle:
            json.dump({"단가 확인": review, "업체 확인": pending_companies}, handle, ensure_ascii=False, indent=2)
        print("Review:", args.review)
    if args.apply and stats["contracts_to_add"]:
        backup = path.with_name(f"{path.name}.{now:%Y%m%d-%H%M%S-%f}.bak")
        with backup.open("xb") as handle:
            handle.write(original)
        with NamedTemporaryFile(dir=path.parent, delete=False) as handle:
            staged = Path(handle.name)
            handle.write(json.dumps(store, ensure_ascii=False, indent=2).encode("utf-8"))
        try:
            if path.read_bytes() != original:
                raise RuntimeError("계약 파일이 검토 중 변경됐습니다. 다시 실행하세요.")
            os.replace(staged, path)
        finally:
            staged.unlink(missing_ok=True)
        assert json.loads(path.read_bytes()) == store
        print("Backup:", backup)


if __name__ == "__main__":
    main()
