"""Stage independent inspections and commit their daily records together."""
from copy import deepcopy
import json
import math
import re
from datetime import datetime
from pathlib import Path
from tkinter import BooleanVar, Listbox, StringVar, Toplevel, ttk, messagebox

import pandas as pd


from .services.daily_input import number


def json_copy(value):
    def normalize(obj):
        if isinstance(obj, dict):
            return {key: normalize(item) for key, item in obj.items()}
        if isinstance(obj, (list, tuple)):
            return [normalize(item) for item in obj]
        if obj is None or isinstance(obj, (str, bool, int)):
            return obj
        # json's default hook is never called for float NaN. Normalize nested
        # Excel/pandas missing values before encoding (including vehicle data).
        if pd.isna(obj):
            return None
        if isinstance(obj, float):
            if not math.isfinite(obj):
                raise ValueError('작업 데이터에 무한대 값이 있습니다. 입력값을 확인하세요.')
            return obj
        if hasattr(obj, 'isoformat'):
            return obj.isoformat()
        if hasattr(obj, 'item'):
            return normalize(obj.item())
        raise TypeError(type(obj).__name__)
    return json.loads(json.dumps(normalize(value), ensure_ascii=False, allow_nan=False))


def worker_fields(index):
    suffix = '' if index == 1 else str(index)
    return [prefix + suffix for prefix in ('User', 'WorkTime', 'OT', 'Meal')]


def participants(plan):
    data = plan['common_data']
    return [{key: data.get(key, '') for key in worker_fields(i)} for i in range(1, 11)]


def participation_record(record):
    """Restore original job inputs without changing the stored accounting fields."""
    result = record.copy()
    raw = record.get('작업별인원')
    if isinstance(raw, str) and raw:
        for person in json.loads(raw):
            result.update(person)
    return result


def work_interval(value):
    times = re.findall(r'(\d{1,2}):(\d{2})', str(value))
    if len(times) != 2:
        return None
    start, end = [int(h) * 60 + int(m) for h, m in times]
    if any(int(m) >= 60 for _, m in times) or start >= 1440 or end > 1440:
        return None
    if end < start or ('익일' in str(value) and end < 1440):
        end += 1440
    return (start, end) if end > start else None


def ot_amount(value):
    text = str(value or '').strip()
    if not text:
        return 0.0
    match = re.search(r'\(([\d,]+)\s*원\)', text)
    return number(match.group(1) if match else text, '작업자 OT 금액')


def allocate_labor(records, date, ot_calculator=None):
    """Assign each worker's time union once; keep source participation separately."""
    people = {}
    meals = {}
    for record in records:
        for i in range(1, 11):
            user, time, ot, meal = worker_fields(i)
            name = str(record.get(user, '') or '').strip()
            if not name:
                record[time] = record[ot] = record[meal] = ''
                continue
            key = re.sub(r'\s+', '', name)
            interval = work_interval(record.get(time, ''))
            amount = ot_amount(record.get(ot, ''))
            if record.get(time) and interval is None:
                raise ValueError(f'{name}: 작업시간을 시작~종료 형식으로 입력하세요.')
            meals[key] = max(meals.get(key, 0), number(record.get(meal, ''), '작업자 일비'))
            record[meal] = ''
            people.setdefault(key, []).append((interval, amount, record, time, ot, meal))
    for key, items in people.items():
        # Highest OT first for identical ranges, so repeated daily amounts count once.
        items.sort(key=lambda x: (x[0][0] if x[0] else float('inf'),
                                  -(x[0][1] if x[0] else 0), -x[1]))
        end_seen = -1
        for interval, amount, record, time, ot, meal in items:
            if interval is None:
                if amount:
                    raise ValueError('OT 금액이 있는 작업자는 작업시간도 입력하세요.')
                continue
            start, end = interval
            remaining_start = max(start, end_seen)
            end_seen = max(end_seen, end)
            if remaining_start >= end:
                record[time] = record[ot] = ''
            elif remaining_start > start:
                def clock(minutes):
                    return f'{minutes // 60:02d}:{minutes % 60:02d}'
                prefix = re.match(r'\s*(\([^)]*\)\s*)?', str(record[time])).group(0)
                original = record[time]
                record[time] = f'{prefix}{clock(remaining_start)}~{clock(end)}'
                ratio = (end - remaining_start) / (end - start)
                if ot_calculator:
                    _, full_cost = ot_calculator(original, pd.to_datetime(date))
                    _, remaining_cost = ot_calculator(record[time], pd.to_datetime(date))
                    if full_cost > 0:
                        ratio = max(0, min(1, remaining_cost / full_cost))
                record[ot] = str(round(amount * ratio)) if amount else ''
        items[0][2][items[0][5]] = str(meals[key]) if meals[key] else ''
    return sum(meals.values())


def resolve_daily_work_site(app):
    site = app.cb_daily_site.get().strip()
    if not site and getattr(getattr(app, 'site_profile', None), 'site_type', None) == 'smb_general':
        site = app.cb_daily_company.get().strip()
        if site:
            app.cb_daily_site.set(site)
    return site


POWER_SOURCE_PREFIX = "power-inspection:"
POWER_STOCK_LINK = "PowerInspectionSourceID"
POWER_STOCK_UNIT = "PowerInspectionStockUnit"


def saved_power_materials(record):
    try:
        materials = json.loads(str(record.get("소모성자재 사용", record.get("소모성자재사용", ""))))
    except ValueError:
        return []
    return [item for item in materials if isinstance(item, dict)] if isinstance(materials, list) else []


def saved_supervisor_chemicals(record):
    try:
        items = json.loads(str(record.get("감독일보 약품", "")))
    except ValueError:
        return {}
    return items if isinstance(items, dict) else {}


def live_supervisor_usage(profile, record):
    prefix = f"{POWER_SOURCE_PREFIX}{profile.profile_id}:"
    source = str(record.get("ClientRequestID", ""))
    if not source.startswith(prefix):
        return None
    from site_apps.central.src.power_inspection_log import inspection_scope, read_inspections, read_rows
    from site_apps.central.src.site_profile import get_power_report_data_dir

    day = pd.to_datetime(record.get("Date")).date().isoformat()
    folder = get_power_report_data_dir(profile)
    inspections = read_inspections(folder / f"power_inspection_{day}.json", profile.profile_id)
    inspection = next((row for row in inspections if prefix + row["id"] == source), None)
    if inspection is None:
        return None
    usage = read_rows(folder / f"power_resource_usage_{day}.json")
    return next((entry for entry in usage if entry.get("scope") == inspection_scope(inspection)
                 and entry.get("method") == inspection.get("method")), None)


def supervisor_chemical_preview(profile, record):
    if not str(record.get("ClientRequestID", "")).startswith(f"{POWER_SOURCE_PREFIX}{profile.profile_id}:"):
        return ""
    from site_apps.central.src.power_inspection_log import resource_value

    saved = saved_supervisor_chemicals(record)
    source_unavailable = False
    try:
        process = live_supervisor_usage(profile, record)
        if process is not None:
            return f"감독일보 약품 사용량 (공정 전체) · {resource_value(process, 'chemicals') or '미기록'}"
    except (OSError, ValueError, TypeError, KeyError, AttributeError):
        source_unavailable = True
    if saved:
        return f"감독일보 약품 사용량 (작업 저장 시점) · {resource_value({'chemical_items': saved}, 'chemicals')}"
    return "감독일보 약품 사용량 · " + ("원본 조회 불가" if source_unavailable else "미기록")


def match_company_consumable(options, method, maker, chemical):
    from site_apps.central.src.models.stock_calculation import chemical_key

    matches = [item for item in options if item["manufacturer"].casefold() == maker.casefold()
               and method in item["methods"] and chemical_key(item["label"]) == chemical]
    if len(matches) != 1 or not matches[0]["unit"]:
        raise ValueError(f"{maker} {chemical}: {method}용 재고 품목의 제조사·단위와 중복 등록 여부를 확인하세요.")
    return matches[0]


def chemical_unit_key(unit):
    key = str(unit).strip().casefold()
    return "can" if key == "캔" else key


def linked_chemical_quantities(record):
    from site_apps.central.src.models.stock_calculation import chemical_key

    source = str(record.get("ClientRequestID", ""))
    if not source.startswith(POWER_SOURCE_PREFIX):
        return "", {}
    totals = {}
    for item in saved_power_materials(record):
        name = chemical_key(item.get("label", ""))
        if not name:
            continue
        try:
            qty = number(item.get("quantity"), "소모품 사용량", True)
        except ValueError:
            continue
        if qty:
            unit = str(item.get("unit") or "").strip()
            amounts = totals.setdefault(name, {})
            amounts[unit] = amounts.get(unit, 0) + qty
    return source, totals


def format_chemical_quantities(amounts):
    return " / ".join(f"{qty:g} {unit}".strip() for unit, qty in sorted(amounts.items()))


def power_consumable_cells(resources, chemical_names):
    from site_apps.central.src.models.stock_calculation import chemical_key

    cells = {name: [] for name in chemical_names}
    other = []
    for item in resources.get("materials", ()):
        name = chemical_key(item["label"])
        quantity = f"{item['quantity']:g} {item['unit']}".strip()
        maker = item.get("manufacturer")
        if maker:
            quantity = f"{quantity} ({maker})"
        if name in cells:
            cells[name].append(quantity)
        else:
            other.append(f"{item['label']} {quantity}")
    linked_names = {name for name, values in cells.items() if values}
    for label, item in resources.get("supervisor_chemicals", {}).items():
        name = chemical_key(label)
        if name in linked_names:
            continue
        quantity = f"{item['quantity']} {item['unit']}"
        if item.get("manufacturer"):
            quantity += f" ({item['manufacturer']})"
        if name in cells:
            cells[name].append(quantity)
        else:
            other.append(f"{label} {quantity}")
    return tuple(" / ".join(values) for values in (*cells.values(), other))


def apply_power_resources(plan, resources):
    plan["power_resources"] = deepcopy(resources)
    main = " / ".join(resources.get("main", ()))
    aux = " / ".join(resources.get("aux", ()))
    for record in (plan["common_data"], *plan["records_to_save"]):
        for index in range(1, 11):
            for key in worker_fields(index):
                record.pop(key, None)
        for index, worker in enumerate(resources.get("workers", ()), 1):
            record.update(dict(zip(worker_fields(index), worker)))
        record.update({"장비명": main, "보조장비": aux,
                       "소모성자재 사용": json.dumps(resources.get("materials", ()), ensure_ascii=False)})


def power_consumables(app):
    from site_apps.central.src.method_catalog import row_classification

    items = {}
    for row in app.materials_df.to_dict("records"):
        if str(row.get("Active", 1)).strip().lower() in ("0", "0.0", "false"):
            continue
        material_id = app.normalize_id(row.get("MaterialID"))
        name = app.clean_nan(row.get("품목명", ""))
        model = app.clean_nan(row.get("모델명", ""))
        methods, role = row_classification(row)
        if material_id and name and (role == "material" or
                (not methods and not role and app._is_consumable_material(f"{name} {model}".strip(), ""))):
            items[material_id] = row
    return items


def power_material_unit(app, row):
    return app.clean_nan(row.get("관리단위", "")) or app.clean_nan(row.get("Unit", ""))


def power_material_options(app):
    from site_apps.central.src.method_catalog import row_classification

    choices = {}
    for material_id, material in power_consumables(app).items():
        name = app.clean_nan(material.get("품목명", ""))
        model = app.clean_nan(material.get("모델명", ""))
        unit = power_material_unit(app, material)
        label = " ".join(filter(None, (name, model)))
        manufacturer = app.clean_nan(material.get("제조사", "")).strip() or "제조사 미등록"
        choices[f"{manufacturer} · {label} [{material_id}] · {unit}"] = {
            "id": material_id, "label": label, "manufacturer": manufacturer, "unit": unit,
            "methods": tuple(sorted(row_classification(material)[0])),
        }
    return choices


def commit_power_consumables(app, plans):
    uses = [(plan, material) for plan in plans for material in plan.get("power_resources", {}).get("materials", ())]
    if not uses:
        return
    from site_apps.central.src.method_catalog import row_classification

    catalog = power_consumables(app)
    transactions = []
    for plan, usage in uses:
        data = plan["common_data"]
        material_id = usage["id"]
        material = catalog.get(material_id)
        if material is None:
            raise ValueError(f"소모품을 재고에서 찾을 수 없습니다. {usage['label']}")
        methods, _ = row_classification(material)
        method = str(data.get("검사방법", "")).strip().upper()
        if methods and method and method not in methods:
            raise ValueError(f"{usage['label']}은 {method} 검사에 등록된 소모품이 아닙니다. 선택을 확인하세요.")
        if usage["unit"] != power_material_unit(app, material):
            raise ValueError(f"{usage['label']}의 재고 단위가 바뀌었습니다. 작업 목록에서 다시 선택하세요.")
        qty = number(usage["quantity"], "소모품 사용량", True)
        if not qty:
            raise ValueError("소모품 사용량은 0보다 커야 합니다.")
        transactions.append({
            "Date": pd.to_datetime(data["Date"]), "MaterialID": material["MaterialID"], "Type": "OUT",
            "Quantity": -qty, "User": plan["all_workers"], "Site": data["Site"],
            "Note": f"발전설비 검사 소모품 사용 · {data['검사품명']}", POWER_STOCK_LINK: data["ClientRequestID"],
            POWER_STOCK_UNIT: usage["unit"],
        })
    app.transactions_df = pd.concat([app.transactions_df, pd.DataFrame(transactions)], ignore_index=True)


def power_import_prices(rows, profile, day, client_name):
    from site_apps.central.src.power_billing_view import compare_daily_inspections, design_path, display_contract_lines
    from site_apps.central.src.services.client_contract_store import load_client_contract_store
    from site_apps.central.src.services.power_billing_claims import contract_covers, decimal, won
    from decimal import DecimalException

    path = design_path(profile)
    if not path.is_file():
        return {}
    design = json.loads(path.read_text(encoding="utf-8"))
    from site_apps.central.src.services.power_closure_report import load_closures
    closures = load_closures(profile)
    store = load_client_contract_store(profile, strict=True)
    clients = {row["client_id"]: row["name"] for row in store["clients"]}
    day_text = day.isoformat()
    contracts = []
    for contract in store["contracts"]:
        client = clients.get(contract["client_id"], "")
        if not client or (client_name and client != client_name) or contract["contract_type"] != "annual_unit":
            continue
        if not contract_covers(contract, day_text):
            continue
        try:
            groups, items = display_contract_lines(contract, design["sections"])
        except (ValueError, DecimalException):
            continue
        contracts.append((contract, client, groups, items))
    _, linked, pending = compare_daily_inspections(design, [(day_text, row) for row in rows])
    results = {row["id"]: {"reason": row["reason"]} for row in pending}
    for row in linked:
        scope = row["scope"]
        closure = closures.get(scope, {})
        matches = []
        for contract, client, groups, items in contracts:
            if closure and closure["contract_no"] in contract["contract_name"]:
                continue
            rate = items.get((scope, row["code"])) or groups.get((scope, row["group"]))
            if rate:
                matches.append((contract, client, rate))
        if len(matches) != 1:
            reason = "일치 단가 여러 건" if matches else "준공 마감" if closure else "일치 계약단가 없음"
            results[row["id"]] = {"reason": reason}
            continue
        contract, client, rate = matches[0]
        price = decimal(rate["unit_price"])
        quantity = decimal(row["settled"])
        results[row["id"]] = {
            "price": int(price), "amount": won(quantity * price), "client": client,
            "contract": contract["contract_id"], "note": f"{quantity:f} {rate['unit']} × {price:,}원/{rate['unit']}",
        }
    return results


def power_inspection_plans(rows, profile, day, existing_ids, prices=None):
    from site_apps.central.src.power_inspection_log import inspection_scope, settlement_hold

    plans = []
    for row in rows:
        source = f"{POWER_SOURCE_PREFIX}{profile.profile_id}:{row['id']}"
        if source in existing_ids or row.get('status') in ('미시행', '제외'):
            continue
        qty = number(row.get('quantity', ''), '검사량')
        if not qty:
            continue
        unit = row['unit']
        note = ' / '.join(part for part in (
            inspection_scope(row), *(row.get(key, '') for key in ('part', 'location', 'status', 'result', 'follow_up')),
        ) if part)
        if row.get('settled') or row.get('measured') or row.get('correction'):
            note += ' / ' + ' · '.join(text for text in (
                f"실측 {row['measured']} {row.get('measured_unit', '')}" if row.get('measured') else '',
                row.get('correction', ''),
                f"정산 {row['settled']} {row.get('settled_unit', '')}" if row.get('settled') else '',
            ) if text)
        pricing = (prices or {}).get(row["id"], {})
        if profile.profile_id == "sinincheon" and settlement_hold(row):
            pricing = {"reason": settlement_hold(row)}
        record = {
            'ClientRequestID': source, 'Date': day, 'Site': profile.work_site_name,
            'EntryTime': datetime.now(), '검사방법': row['method'], '검사품명': row['item'],
            '검사량': qty, 'Usage': qty, 'Unit': unit, 'MaterialID': '', '장비명': '',
            '업체명': '', '구분': '발전설비', '검사구분': 'REP' if row.get('status') == '재검' else 'ORI',
            '단가': pricing.get('price', 0), '검사비': pricing.get('amount', 0),
            '조건1': pricing.get('note', pricing.get('reason', '')),
            'Note': ' / '.join(filter(None, (note, pricing.get('note') or pricing.get('reason')))),
        }
        if row.get('settled'):
            record['환산물량'] = number(row['settled'], '정산물량')
        plans.append(dict(common_data=record.copy(), records_to_save=[record], power_pricing=pricing,
                          company_data_list=[], all_workers='', workers_list=[]))
        existing_ids.add(source)
    return plans


def power_source_snapshot(row, resources):
    # Evidence can be attached after import without changing work or pricing.
    return {"inspection": {k: v for k, v in row.items() if k not in ("photos", "evidence")},
            "resources": deepcopy(resources)}


def supervisor_resources_by_group(usage):
    groups = {}
    for entry in usage:
        key = (entry["scope"], entry["method"])
        if key in groups:
            raise ValueError(f"{key[0]} {key[1]} 감독일보에 중복된 투입 내역이 있습니다.")
        groups[key] = entry
    return groups


def verify_power_import(plans, profile, day, client):
    from .power_inspection_log import read_inspections, read_rows, inspection_scope, settlement_hold
    from .site_profile import get_power_report_data_dir

    folder = get_power_report_data_dir(profile)
    rows = read_inspections(folder / f"power_inspection_{day.isoformat()}.json", profile.profile_id)
    by_id = {f"{POWER_SOURCE_PREFIX}{profile.profile_id}:{row['id']}": row for row in rows}
    if len(by_id) != len(rows):
        raise ValueError("검사일보에 중복된 검사 번호가 있습니다.")
    usage = supervisor_resources_by_group(read_rows(folder / f"power_resource_usage_{day.isoformat()}.json"))
    prices = power_import_prices(rows, profile, day, client)
    for plan in plans:
        source = str(plan["common_data"].get("ClientRequestID", ""))
        if not source.startswith(POWER_SOURCE_PREFIX):
            continue
        row = by_id.get(source)
        if row is None:
            raise ValueError("원본 검사 기록이 없습니다. 작업 목록과 검사일보를 확인하세요.")
        group = (inspection_scope(row), row["method"])
        if plan.get("power_source") != power_source_snapshot(row, usage.get(group, {})):
            raise ValueError(f"{group[0]} {group[1]} 검사·감독일보의 최신 자료를 다시 가져와 주세요.")
        current = {"reason": settlement_hold(row)} if settlement_hold(row) else prices.get(row["id"], {})
        if plan.get("power_pricing") != current:
            raise ValueError(f"{group[0]} {group[1]} 계약단가 또는 정산 근거가 바뀌었습니다. 다시 가져와 주세요.")


def link_supervisor_resources(plans, rows, usage, profile_id, day, saved_ids, staged):
    from site_apps.central.src.power_inspection_log import inspection_scope, resource_equipment_role
    from site_apps.central.src.services.ot_calculator import ot_breakdown

    groups = {f"{POWER_SOURCE_PREFIX}{profile_id}:{row['id']}": (inspection_scope(row), row['method'])
              for row in rows}
    recorded = {groups[source] for source in saved_ids if source in groups}
    by_group = supervisor_resources_by_group(usage)
    originals = {f"{POWER_SOURCE_PREFIX}{profile_id}:{row['id']}": row for row in rows}
    previous = {tuple(plan["supervisor_group"]): plan.get("power_resources", {})
                for plan in staged if plan.get("supervisor_owner")}
    for plan in plans:
        source = plan["common_data"]["ClientRequestID"]
        group = groups[source]
        plan["supervisor_group"] = [*group, str(day)]
        kept = next((item.get("power_resources", {}) for item in staged
                     if item["common_data"].get("ClientRequestID") == source), {})
        entry = by_group.get(group, {})
        plan["power_source"] = power_source_snapshot(originals[source], entry)
        owner = group not in recorded
        recorded.add(group)
        plan["supervisor_owner"] = owner
        crew, equipment = [], {}
        if owner:
            meals = {worker[0]: worker[3] for worker in previous.get(tuple(plan["supervisor_group"]), kept).get("workers", ())}
            people = entry.get("personnel_items", ())
            if len(people) > 10:
                raise ValueError(f"{' / '.join(group)} 작업자가 10명을 초과합니다. 현장별 탭은 최대 10명까지 반영할 수 있습니다.")
            for person in people:
                name, hours = person["name"], person.get("worktime", "")
                if work_interval(hours) is None:
                    raise ValueError(f"{name}: 감독일보에서 시작~종료 작업시간을 입력한 뒤 다시 가져오세요.")
                breakdown = ot_breakdown(hours, day)
                declared = number(person.get("ot_hours", ""), "감독일보 OT")
                if round(declared * 60) != round(breakdown["hours"] * 60):
                    raise ValueError(f"{name} ({hours}) 감독일보 OT {declared:g}시간과 "
                                     f"일일기록 계산값 {breakdown['hours']:g}시간이 다릅니다. "
                                     "작업일과 감독일보 시간대를 확인하세요.")
                amount = breakdown["amount"]
                crew.append((name, hours, str(amount), meals.get(name, "")))
            equipment = entry.get("equipment_items", {})
        plan["supervisor_equipment"] = equipment
        by_role = {"main": [], "aux": [], "": []}
        for name, item in equipment.items():
            by_role[resource_equipment_role(group[1], name, item)].append(name)
        apply_power_resources(plan, dict(kept, workers=crew, main=by_role["main"], aux=by_role["aux"],
                                         supervisor_chemicals=entry.get("chemical_items", {}) if owner else {}))


def combine_plans(plans, shared, ot_calculator=None):
    """Preserve each inspection's crew, sharing only daily site/vehicle expenses."""
    result = deepcopy(plans)
    first = True
    labor_records = []
    for plan in result:
        common = plan['common_data']
        for key in ('Date', 'Site', '업체명'):
            common[key] = shared[key]
        if '발주처' in shared:
            common['발주처'] = shared['발주처']
        crew = participants(plan)
        names = [str(person.get(worker_fields(i)[0], '') or '').strip() for i, person in enumerate(crew, 1)]
        plan['workers_list'] = [name for name in names if name]
        plan['all_workers'] = ', '.join(plan['workers_list'])
        for row_index, record in enumerate(plan['records_to_save']):
            for key in ('Date', 'Site', '업체명'):
                record[key] = shared[key]
            if '발주처' in shared:
                record['발주처'] = shared['발주처']
            for key in list(record):
                if re.fullmatch(r'(User|WorkTime|OT|Meal)\d*', key) or key in (
                    '차량번호', '주행거리', '차량점검', '차량비고', 'DailyMemo', 'OT시간', 'OT금액'):
                    record[key] = ''
            record['출장비'] = record['일식'] = 0.0
            if row_index == 0:
                for person in crew:
                    record.update(person)
                record['작업별인원'] = json.dumps(crew, ensure_ascii=False)
                record['참여인원'] = plan['all_workers']
                record['참여시간'] = ' / '.join(f"{names[i-1]}: {person.get(worker_fields(i)[1], '')}" for i, person in enumerate(crew, 1) if names[i-1])
                record['참여OT'] = ' / '.join(f"{names[i-1]}: {person.get(worker_fields(i)[2], '') or '0'}" for i, person in enumerate(crew, 1) if names[i-1])
                chemicals = plan.get("power_resources", {}).get("supervisor_chemicals", {})
                if chemicals:
                    details = ", ".join(f"{name} {item['quantity']} {item['unit']}" for name, item in chemicals.items())
                    record["Note"] = " / ".join(filter(None, (record.get("Note"), f"감독일보 약품: {details}")))
                    record["감독일보 약품"] = json.dumps(chemicals, ensure_ascii=False)
                labor_records.append(record)
            if first:
                record.update({key: value for key, value in shared.items()
                               if key not in ('Date', 'Site', '업체명', '발주처') and not re.fullmatch(r'(User|WorkTime|OT|Meal)\d*', key)})
                record['검사비'] += shared['출장비']
                first = False
    meals = allocate_labor(labor_records, shared['Date'], ot_calculator)
    if labor_records:
        labor_records[0]['일식'] = meals if meals else shared.get('일식', 0)
    return result


def commit_plans(app, plans):
    """One database save; restore in-memory records and stock on failure."""
    frame_names = ('daily_usage_df', 'transactions_df', 'materials_df', 'monthly_usage_df')
    frames = {name: getattr(app, name).copy(deep=True) for name in frame_names}
    list_names = ('sites', 'users', 'vehicles', 'daily_units', 'equipments')
    lists = {name: list(getattr(app, name)) for name in list_names}
    try:
        count = sum(app._commit_usage_plan(plan, auto_save=False) for plan in plans)
        commit_power_consumables(app, plans)
        if not app.save_data(require_primary=True):
            raise RuntimeError('일괄 저장하지 못했습니다. 입력 목록은 유지됩니다. 파일 상태를 확인한 뒤 다시 저장하세요.')
        return count
    except Exception:
        for name, value in frames.items():
            setattr(app, name, value)
        for name, value in lists.items():
            getattr(app, name)[:] = value
        raise


class InspectionBatch(ttk.LabelFrame):
    def import_power_inspections(self):
        from site_apps.central.src.power_inspection_log import read_inspections, read_rows
        from site_apps.central.src.site_profile import get_power_report_data_dir

        app = self.app
        profile = app.site_profile
        site = resolve_daily_work_site(app)
        if site and site != profile.work_site_name:
            messagebox.showwarning('검사일보 가져오기', f'현장명을 {profile.work_site_name}으로 선택한 뒤 가져오세요.', parent=self)
            return
        if self.editing is not None:
            messagebox.showwarning('검사일보 가져오기', '현재 수정 중인 작업을 먼저 반영해 주세요.', parent=self)
            return
        try:
            day = app.ent_daily_date.get_date()
            path = get_power_report_data_dir(profile) / f"power_inspection_{day.isoformat()}.json"
            source_ids = set(app.daily_usage_df.get('ClientRequestID', ()))
            rows = read_inspections(path, profile.profile_id)
            client_name = app.cb_daily_client.get().strip()
            prices = power_import_prices(rows, profile, day, client_name)
            plans = power_inspection_plans(rows, profile, day, source_ids, prices)
            if profile.profile_id == "sinincheon":
                usage = read_rows(path.with_name(f"power_resource_usage_{day.isoformat()}.json"))
                link_supervisor_resources(plans, rows, usage, profile.profile_id, day,
                                          app.daily_usage_df.get('ClientRequestID', ()), self.plans)
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror('검사일보 가져오기', str(error), parent=self)
            return
        if not plans:
            messagebox.showinfo('검사일보 가져오기', '선택한 날짜에 새로 가져올 검사 실적이 없습니다.', parent=self)
            return
        app.cb_daily_site.set(profile.work_site_name)
        clients = {plan['power_pricing']['client'] for plan in plans if 'client' in plan['power_pricing']}
        if not client_name and len(clients) == 1:
            app.cb_daily_client.set(next(iter(clients)))
        if not client_name and len(clients) > 1:
            messagebox.showwarning('검사일보 가져오기', '여러 발주처 계약에 연결됩니다. 발주처를 선택한 뒤 가져오세요.', parent=self)
            return
        incoming = {plan['common_data']['ClientRequestID']: plan for plan in json_copy(plans)}
        for index, plan in enumerate(self.plans):
            key = plan['common_data'].get('ClientRequestID')
            if key in incoming:
                refreshed = incoming.pop(key)
                if 'power_resources' in plan and 'supervisor_group' not in refreshed:
                    apply_power_resources(refreshed, plan['power_resources'])
                self.plans[index] = refreshed
        self.plans.extend(incoming.values())
        self.render()
        if len(plans) == 1:
            imported_id = plans[0]['common_data']['ClientRequestID']
            index = next(i for i, plan in enumerate(self.plans)
                         if plan['common_data'].get('ClientRequestID') == imported_id)
            self.tree.selection_set(str(index))
            self.tree.see(str(index))
        priced = sum('price' in plan['power_pricing'] for plan in plans)
        linked = '\n감독일보 작업자·장비는 호기·공정별 한 작업에 반영했습니다.' if profile.profile_id == "sinincheon" else ''
        if profile.profile_id == "sinincheon" and priced < len(plans):
            linked += f'\n단가 미적용 {len(plans) - priced}건은 정산 근거를 확인하세요. 재검료와 할증은 자동 적용하지 않습니다.'
        messagebox.showinfo('검사일보 가져오기', f'{day} 검사 실적 {len(plans)}건 반영 · 계약단가 적용 {priced}건.'
                            f'{linked}\n계산조건과 검사비를 확인한 뒤 저장하세요.', parent=self)

    def __init__(self, parent, app, *, power_inspections_enabled=False):
        super().__init__(parent, padding=5)
        self.app = app
        self.plans = []
        self.editing = None
        self.collapsed_vehicle_boxes = {}
        self.vehicle_reopen_button = ttk.Button(
            app.daily_input_actions, command=self.expand_vehicle_editors)
        bar = ttk.Frame(self)
        bar.pack(fill='x', pady=2)
        ttk.Button(bar, text='✏️ 선택 작업 수정', command=self.edit, style='Info.TButton').pack(side='left', padx=3)
        if power_inspections_enabled:
            ttk.Button(bar, text='선택 작업에 일괄 반영',
                       command=self.open_power_batch_apply, style='Info.TButton').pack(side='left', padx=3)
        ttk.Button(bar, text='🗑️ 선택 삭제', command=self.remove, style='Danger.TButton').pack(side='left', padx=2)
        ttk.Button(bar, text='🧹 목록 비우기', command=self.clear, style='Warning.TButton').pack(side='left', padx=3)
        self.summary = ttk.Label(bar, font=('Malgun Gothic', 10, 'bold'), foreground='#1565c0')
        self.summary.pack(side='left', padx=8)
        ttk.Button(bar, text='ℹ️ 사용 안내', command=self.show_help, style='Secondary.TButton').pack(side='right', padx=2)
        cols = ('method', 'pipe', 'item', 'material', 'quantity', 'unit', 'price', 'fee', 'condition', 'workers', 'times', 'ots', 'aux_equipment')
        area = ttk.Frame(self)
        area.pack(fill='both', expand=True)
        self.chemical_names = tuple(app.ndt_materials_all) if power_inspections_enabled else ()
        chemical_columns = tuple(f"chemical_{index}" for index in range(len(self.chemical_names)))
        consumable_columns = (*chemical_columns, "other_consumables") if power_inspections_enabled else ()
        tree_columns = (*cols, *consumable_columns)
        self.tree = ttk.Treeview(area, columns=tree_columns, show='headings', height=5, selectmode='extended')
        for key, title, width in zip(cols, ('방법', '관경', '검사품명', '품목/장비', '검사량', '단위', '단가', '검사비', '계산조건', '참여 인원', '참여 시간', '참여 OT', '보조장비'),
                                     (65, 75, 100, 140, 90, 75, 90, 110, 170, 160, 230, 150, 220)):
            self.tree.heading(key, text=title, anchor='center')
            self.tree.column(key, width=width, minwidth=45, anchor='center', stretch=False)
        self.tree.pack(side='left', fill='both', expand=True)
        scroll = ttk.Scrollbar(area, orient='vertical', command=self.tree.yview)
        scroll.pack(side='right', fill='y')
        self.tree.configure(yscrollcommand=scroll.set)
        horizontal = ttk.Scrollbar(self, orient='horizontal', command=self.tree.xview)
        self.sinincheon = sinincheon = getattr(getattr(app, 'site_profile', None), 'profile_id', None) == 'sinincheon'
        if sinincheon:
            from .views.desktop_theme import format_power_toolbar
            format_power_toolbar(bar)
            self.summary.configure(foreground='#18568B')
            self.tree.configure(style='PowerTree.Treeview')
            horizontal.pack(side='bottom', fill='x', before=area)
        else:
            horizontal.pack(fill='x')
        self.tree.configure(xscrollcommand=horizontal.set)
        self.power_inspections_enabled = power_inspections_enabled
        if power_inspections_enabled:
            self.base_columns = cols
            self.chemical_columns = chemical_columns
            self.tree.heading("material", text="장비", anchor="center")
            for key, title in zip(consumable_columns, (*self.chemical_names, "기타 소모품")):
                self.tree.heading(key, text=title, anchor="center")
                self.tree.column(key, width=120 if key != "other_consumables" else 220,
                                 minwidth=55, stretch=False, anchor="center")
            for key, title, width in (("workers", "인원", 65), ("times", "작업시간", 135), ("ots", "OT 합계", 85)):
                self.tree.heading(key, text=title, anchor="center")
                self.tree.column(key, width=width)
            if sinincheon:
                for key, width in (("item", 260), ("material", 255), ("aux_equipment", 380),
                                   ("condition", 230), ("times", 230)):
                    self.tree.column(key, width=width)
            self.tree.bind('<<TreeviewSelect>>', self.sync_power_method, add='+')
        save_bar = ttk.Frame(getattr(app, 'daily_save_bar', self))
        save_bar.pack(fill='x', pady=(6, 0))
        self.footer_summary = ttk.Label(save_bar)
        self.footer_summary.pack(side='left')
        app.btn_daily_save = ttk.Button(save_bar, command=app.add_daily_usage_entry, style='Action.TButton')
        app.btn_daily_save.pack(side='right')
        self.tree.bind('<Double-1>', lambda event: self.edit())
        self.render()

    def serialize(self):
        return json_copy(self.plans)

    def show_help(self):
        messagebox.showinfo('작업 목록 사용 안내',
            '방법·관경별 입력 → 자동 산출 또는 단가 입력 → 작업 목록에 추가 → 목록 확인 → 저장\n\n'
            '참여 체크된 인원·시간·OT만 작업별 보관합니다. 체크를 해제해도 명단은 유지됩니다.\n'
            '겹치는 시간·OT는 중복 집계하지 않습니다. 원래 입력값은 참여 인원·시간·OT 열에서 확인하세요.',
            parent=self)

    def restore(self, plans):
        # Sessions contain staged work, never executable commands.
        restored = json_copy(plans)
        if not isinstance(restored, list) or any(not isinstance(p, dict) or
                not isinstance(p.get('common_data'), dict) or not p.get('records_to_save')
                for p in restored):
            raise ValueError('일괄 작업 세션 형식이 올바르지 않습니다.')
        self.plans = restored
        self.editing = None
        self.render()

    def snapshot(self):
        data = self.app._get_usage_session_data()
        data.pop('inspection_batch', None)
        data['ndt_vars'] = {key: getattr(self.app, key).get() for key in (
            'ndt_work_time_var', 'ndt_source_var', 'ndt_thickness_var', 'ndt_pipe_var',
            'ndt_overhead_var', 'ndt_tech_var', 'ndt_ori_joint_var', 'ndt_ori_qty_var',
            'ndt_rep_joint_var', 'ndt_rep_qty_var', 'ndt_rej_joint_var', 'ndt_report_pipe_var')}
        data['ndt_costs'] = {key: getattr(self.app, key, 0) for key in (
            '_last_ndt_factor', '_last_ndt_adj_qty', '_last_ndt_mat_cost',
            '_last_ndt_lab_cost', '_last_ndt_overhead', '_last_ndt_tech')}
        data['worker_meals'] = {str(i): getattr(self.app, f'worker_group{i}').get_meal().strip()
                                for i in range(1, 11) if hasattr(self.app, f'worker_group{i}')}
        return data

    def add(self):
        app = self.app
        try:
            site = resolve_daily_work_site(app)
            method = app.cb_daily_test_method.get().strip().upper()
            if not site or not method:
                raise ValueError('현장명과 검사방법을 입력하세요.')
            if not app.ent_daily_inspection_item.get().strip():
                raise ValueError('검사품명을 입력하세요.')
            qty = number(app.ent_daily_test_amount.get(), '검사량', True)
            rate = number(app.ent_daily_unit_price.get(), '단가', True)
            if qty <= 0 or not app.cb_daily_unit.get().strip():
                raise ValueError('검사량은 0보다 커야 하며 단위를 입력해야 합니다.')
            number(qty * rate, '검사비')
            for key in ('ndt_ori_joint_var', 'ndt_ori_qty_var', 'ndt_rep_joint_var', 'ndt_rep_qty_var', 'ndt_rej_joint_var'):
                number(getattr(app, key).get(), 'ORI/REP/REJ 수량')
            if app.ndt_loc_type_var.get() == '핫태핑':
                raise ValueError('핫태핑은 기존 단건 저장을 이용하세요. 이 목록은 일반 검사 작업용입니다.')
            if method != 'RT' and not app.ndt_rep_joint_var.get().strip():
                app.ndt_ori_qty_var.set(str(qty))
            # Resolve only known material IDs here; staging must never register or save stock.
            display = app.cb_daily_material.get().strip()
            mat_id = display
            from site_apps.central.src.material_selection import resolve_daily_material
            selected_material_id = resolve_daily_material(app, display)
            if selected_material_id is not None:
                mat_id = selected_material_id
            if display and mat_id == display and app._is_consumable_material(display, method):
                raise ValueError('소모품은 품목 검색에서 등록된 자재를 선택하세요. 그래야 일괄 저장 시 재고가 차감됩니다.')
            plan = app._add_single_usage_record_logic(mat_id, app.ent_daily_date.get_date(), site,
                                                     auto_save=False, prepare_only=True)
            seen_workers = set()
            for i in range(1, 11):
                user, time, ot, meal = worker_fields(i)
                name = str(plan['common_data'].get(user, '') or '').strip()
                if not name:
                    continue
                normalized = re.sub(r'\s+', '', name)
                if normalized in seen_workers:
                    raise ValueError(f'{name}: 같은 작업의 참여 인원에 중복 입력되어 있습니다.')
                seen_workers.add(normalized)
                time_value = plan['common_data'].get(time, '')
                amount = ot_amount(plan['common_data'].get(ot, ''))
                number(plan['common_data'].get(meal, ''), '작업자 일비')
                if (time_value or amount) and work_interval(time_value) is None:
                    raise ValueError(f'{name}: 작업시간을 시작~종료 형식으로 입력하세요.')
            primary = next((r for r in plan['records_to_save'] if r.get('검사구분') != 'REP'), plan['records_to_save'][0])
            primary['검사비'] = int(qty * rate)
            # PAUT/UT never carry chemicals or RT retake counts from a previously selected method.
            if app.cb_daily_test_method.get().strip().upper() in ('PAUT', 'UT'):
                for record in plan['records_to_save']:
                    for key in record:
                        if key.startswith(('NDT_', 'RTK_')):
                            record[key] = 0.0
                for company in plan['company_data_list']:
                    company['ndt_data'] = {}
            plan['editor'] = self.snapshot()
            plan['material_display'] = display
            plan = json_copy(plan)
            if self.editing is None:
                self.plans.append(plan)
            else:
                self.plans[self.editing] = plan
                self.editing = None
            self.render()
            self.reset_job_fields()
            self.collapse_vehicle_editors()
        except Exception as exc:
            messagebox.showwarning('작업 담기', str(exc))

    def refresh_vehicle_editor_button(self):
        self.collapsed_vehicle_boxes = {
            box: placement for box, placement in self.collapsed_vehicle_boxes.items()
            if box.winfo_exists()}
        count = len(self.collapsed_vehicle_boxes)
        if count:
            self.vehicle_reopen_button.config(
                text=f'차량점검 입력됨 ({count}대 · 미저장) · 펼치기')
            self.vehicle_reopen_button.pack(side='left', padx=8)
        else:
            self.vehicle_reopen_button.pack_forget()

    def collapse_vehicle_editors(self):
        # Hide only floating editors. Their live widgets remain the source used
        # by shared() and session snapshots until the user actually saves.
        for key in getattr(self.app, 'vehicle_inspections', {}):
            box = self.app.draggable_items.get(key)
            if box is None or not box.winfo_exists():
                continue
            placement = box.place_info()
            if not placement:
                continue
            self.collapsed_vehicle_boxes[box] = placement
            box.place_forget()
            if not getattr(box, '_batch_collapse_bound', False):
                def on_destroy(event, container=box):
                    if event.widget is container:
                        self.collapsed_vehicle_boxes.pop(container, None)
                        self.after_idle(self.refresh_vehicle_editor_button)
                box.bind('<Destroy>', on_destroy, add='+')
                box._batch_collapse_bound = True
        self.refresh_vehicle_editor_button()

    def expand_vehicle_editors(self):
        for box, placement in list(self.collapsed_vehicle_boxes.items()):
            if box.winfo_exists():
                box.place(**placement)
                box.lift()
        self.collapsed_vehicle_boxes.clear()
        self.refresh_vehicle_editor_button()

    def sync_power_method(self, _event=None):
        selected = self.tree.selection()
        if self.editing is not None or len(selected) != 1:
            return
        data = self.plans[int(selected[0])]['common_data']
        if str(data.get('ClientRequestID', '')).startswith(POWER_SOURCE_PREFIX):
            method = str(data.get('검사방법', '')).strip().upper()
            if method and method != self.app.cb_daily_test_method.get():
                # The traced method variable refreshes detail panels without applying manual-entry defaults.
                self.app.cb_daily_test_method.set(method)

    def apply_company_consumables(self):
        selected = self.tree.selection()
        if not selected and not self.plans and self.save_loaded_consumables():
            return
        if len(selected) != 1 or not str(self.plans[int(selected[0])]["common_data"].get(
                "ClientRequestID", "")).startswith(POWER_SOURCE_PREFIX):
            messagebox.showinfo("소모품 반영", "등록할 작업 목록에서 검사일보로 가져온 작업 한 건을 선택하세요.", parent=self)
            return
        plan = self.plans[int(selected[0])]
        try:
            materials, fields = self.company_consumables(plan)
        except ValueError as error:
            messagebox.showwarning("소모품 반영", str(error), parent=self)
            return
        resources = dict(plan.get("power_resources", {}), materials=materials)
        apply_power_resources(plan, resources)
        for entry in fields:
            entry.delete(0, "end")
        self.render()
        self.tree.selection_set(selected)

    def save_loaded_consumables(self):
        app = self.app
        edit_source = getattr(app, '_daily_edit_source', None)
        if edit_source is None:
            return False
        index, snapshot = edit_source
        source = str(snapshot.get('ClientRequestID', ''))
        if not source.startswith(POWER_SOURCE_PREFIX):
            return False
        try:
            records = app.daily_usage_df
            if index not in records.index or not records.loc[index].equals(snapshot):
                raise ValueError('저장된 기록이 변경되었습니다. 최근 기록에서 다시 불러오세요.')
            if (pd.to_datetime(snapshot['Date']).date() != app.ent_daily_date.get_date()
                    or str(snapshot['Site']).strip() != resolve_daily_work_site(app)):
                raise ValueError('불러온 기록과 입력 화면의 날짜·현장이 다릅니다. 최근 기록에서 다시 불러오세요.')
            original = saved_power_materials(snapshot)
            plan = {'common_data': snapshot.to_dict(), 'power_resources': {'materials': original},
                    'all_workers': ', '.join(str(snapshot.get(worker_fields(i)[0]) or '')
                                             for i in range(1, 11) if app.clean_nan(snapshot.get(worker_fields(i)[0])))}
            materials, _ = self.company_consumables(plan)
            old_quantities = {item['id']: (item['quantity'], item['unit']) for item in original}
            new_quantities = {item['id']: (item['quantity'], item['unit']) for item in materials}
            if old_quantities != new_quantities:
                transactions = app.transactions_df
                app.daily_usage_df = records.copy(deep=True)
                app.transactions_df = transactions.copy(deep=True)
                try:
                    if POWER_STOCK_LINK in transactions:
                        app.transactions_df = transactions.loc[transactions[POWER_STOCK_LINK].fillna('') != source].copy()
                    plan['power_resources']['materials'] = materials
                    commit_power_consumables(app, [plan])
                    matched = app.daily_usage_df['ClientRequestID'] == source
                    app.daily_usage_df.loc[matched, '소모성자재 사용'] = json.dumps(materials, ensure_ascii=False)
                    if not app.save_data(require_primary=True):
                        raise RuntimeError('원본 파일에 저장하지 못했습니다.')
                except Exception:
                    app.daily_usage_df, app.transactions_df = records, transactions
                    raise
                app._daily_edit_source = (index, app.daily_usage_df.loc[index].copy(deep=True))
                app.update_stock_view()
                app.update_transaction_view()
                app.update_daily_usage_view()
                app.update_recent_entries_view()
        except Exception as error:
            messagebox.showerror('약품 사용량 저장', str(error), parent=self)
            return True
        messagebox.showinfo('약품 사용량 저장', '불러온 작업의 약품 사용량을 저장했습니다.', parent=self)
        return True

    def company_consumables(self, plan):
        method = str(plan["common_data"].get("검사방법", "")).strip().upper()
        options = power_material_options(self.app).values()
        filled_source, filled_units = getattr(self, "_supervisor_fill", (None, {}))
        source = plan["common_data"].get("ClientRequestID")
        updates, fields = {}, []
        for section in self.app.ndt_company_entries:
            maker = section["_company"].get().strip()
            for chemical, entry in section.items():
                if chemical == "_company" or not entry.get().strip():
                    continue
                if not maker:
                    raise ValueError("수량을 입력한 줄의 회사코드에 재고 제조사를 선택하세요.")
                item = match_company_consumable(options, method, maker, chemical)
                expected = filled_units.get((maker.casefold(), chemical))
                if expected is not None and (source != filled_source or chemical_unit_key(item["unit"]) != expected):
                    raise ValueError(f"{maker} {chemical}: 수량을 채운 대표 작업과 감독일보·재고 단위를 확인하세요.")
                if item["id"] in updates:
                    raise ValueError(f"{maker} {chemical}의 수량은 한 줄에 입력하세요.")
                updates[item["id"]] = dict(item, quantity=number(entry.get(), chemical, True))
                fields.append(entry)
        if not updates:
            raise ValueError("반영할 약품 수량을 입력하세요.")
        materials = {item["id"]: item for item in plan.get("power_resources", {}).get("materials", ())}
        materials.update(updates)
        return [item for item in materials.values() if item["quantity"]], fields

    def fill_supervisor_consumables(self):
        from site_apps.central.src.models.stock_calculation import chemical_key

        app = self.app
        try:
            selected = self.tree.selection()
            if self.plans:
                if len(selected) != 1:
                    raise ValueError("등록할 작업 목록에서 공정 대표 작업 한 건을 선택하세요.")
                plan = self.plans[int(selected[0])]
                if not plan.get("supervisor_owner"):
                    raise ValueError("이 공정의 감독일보 투입 내역이 반영된 대표 작업을 선택하세요.")
                record = plan["common_data"]
            else:
                edit_source = getattr(app, "_daily_edit_source", None)
                if edit_source is None:
                    raise ValueError("최근 기록에서 감독일보 약품이 반영된 대표 작업을 먼저 여세요.")
                _, record = edit_source
                if not saved_supervisor_chemicals(record):
                    raise ValueError("이 작업에는 공정 대표 약품 기록이 없습니다.")
            if (pd.to_datetime(record["Date"]).date() != app.ent_daily_date.get_date()
                    or str(record["Site"]).strip() != resolve_daily_work_site(app)):
                raise ValueError("대표 작업과 화면의 날짜·현장이 다릅니다.")
            usage = live_supervisor_usage(app.site_profile, record)
            chemicals = (usage or {}).get("chemical_items", {})
            if not chemicals:
                raise ValueError("감독일보에 저장된 약품 사용량이 없습니다.")
            options = tuple(power_material_options(app).values())
            method = str(record["검사방법"]).strip().upper()
            prepared, units, can_to_each = {}, {}, []
            for label, entry in chemicals.items():
                chemical = chemical_key(label)
                maker = str(entry.get("manufacturer") or "").strip()
                if chemical not in app.ndt_materials_all or not maker:
                    raise ValueError(f"{label}: 감독일보에서 약품과 제조사를 확인하세요.")
                item = match_company_consumable(options, method, maker, chemical)
                unit = chemical_unit_key(entry["unit"])
                stock_unit = chemical_unit_key(item["unit"])
                if unit == "can" and stock_unit == "ea":
                    can_to_each.append(f"{item['manufacturer']} {label}")
                elif unit != stock_unit:
                    raise ValueError(f"{maker} {label}: 감독일보 단위({entry['unit']})와 재고 단위({item['unit']})가 다릅니다.")
                maker = item["manufacturer"]
                quantities = prepared.setdefault(maker, {})
                if chemical in quantities:
                    raise ValueError(f"{maker} {label}: 감독일보에 같은 약품이 중복되어 있습니다.")
                number(entry["quantity"], label, True)
                quantities[chemical] = str(entry["quantity"])
                units[maker.casefold(), chemical] = stock_unit
        except (OSError, ValueError, KeyError, TypeError) as error:
            messagebox.showwarning("감독일보 수량 채우기", str(error), parent=self)
            return

        if can_to_each and not messagebox.askyesno(
            "약품 포장 단위 확인",
            f"{', '.join(can_to_each)}\n감독일보 1 CAN을 재고 1 EA로 처리해도 될까요?",
            parent=self,
        ):
            return
        entries = app.ndt_company_entries
        if any(widget.get().strip() for section in entries for key, widget in section.items() if key != "_company"):
            if not messagebox.askyesno("감독일보 수량 채우기", "현재 입력칸의 수량을 감독일보 값으로 바꿀까요?", parent=self):
                return
        while len(entries) > len(prepared):
            app.remove_last_ndt_company()
        while len(entries) < len(prepared):
            app.add_ndt_company_section()
        for section, (maker, quantities) in zip(entries, prepared.items()):
            section["_company"].set(maker)
            for chemical, widget in section.items():
                if chemical != "_company":
                    widget.delete(0, "end")
                    widget.insert(0, quantities.get(chemical, ""))
        self._supervisor_fill = (record.get("ClientRequestID"), units)

    def open_power_batch_apply(self):
        selected = self.tree.selection()
        if not selected or any(not str(self.plans[int(index)]['common_data'].get(
                'ClientRequestID', '')).startswith(POWER_SOURCE_PREFIX) for index in selected):
            messagebox.showinfo('일괄 반영', '검사일보에서 가져온 작업을 목록에서 선택하세요.', parent=self)
            return
        dialog = Toplevel(self)
        dialog.title('선택 작업에 일괄 반영')
        dialog.transient(self.winfo_toplevel())
        dialog.grab_set()
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text=f'선택한 {len(selected)}개 작업에 상단 입력 내용을 반영합니다.').pack(anchor='w', pady=(0, 6))
        flags = {}
        for key, label in (('equipment', '검사 정보 · 주 장비와 보조장비'),
                           ('materials', '검사방법 상세 · 약품 사용량'),
                           ('workers', '작업자 · 참여 인원, 근무시간, OT, 일비')):
            flags[key] = BooleanVar(dialog)
            checkbox = ttk.Checkbutton(frame, text=label, variable=flags[key])
            checkbox.pack(anchor='w')
            if key in ('equipment', 'workers') and any('supervisor_group' in self.plans[int(i)] for i in selected):
                checkbox.state(['disabled'])
            if key == 'materials' and len(selected) != 1:
                checkbox.state(['disabled'])
                ttk.Label(frame, text='약품 사용량은 작업 한 건을 선택할 때 반영할 수 있습니다.').pack(anchor='w')

        def apply():
            try:
                self.apply_power_batch(selected, {key for key, flag in flags.items() if flag.get()})
            except ValueError as error:
                messagebox.showwarning('일괄 반영', str(error), parent=dialog)
                return
            dialog.destroy()

        buttons = ttk.Frame(frame)
        buttons.pack(fill='x', pady=(8, 0))
        ttk.Button(buttons, text='반영', command=apply).pack(side='right')
        ttk.Button(buttons, text='취소', command=dialog.destroy).pack(side='right', padx=4)

    def power_batch_workers(self):
        from site_apps.central.src.services.ot_calculator import ot_breakdown
        from site_apps.central.src.worker_selection import worker_is_selected

        crew, names = [], set()
        day = self.app.ent_daily_date.get_date()
        for index in range(1, 11):
            group = getattr(self.app, f'worker_group{index}', None)
            if group is None or not worker_is_selected(group):
                continue
            name = group.get_worker().strip()
            if not name:
                continue
            hours, ot, meal = (get().strip() for get in (group.get_time, group.get_ot, group.get_meal))
            key = re.sub(r'\s+', '', name)
            if key in names:
                raise ValueError(f'{name}: 같은 작업자가 중복 선택되어 있습니다.')
            if (hours or ot) and work_interval(hours) is None:
                raise ValueError(f'{name}: 작업시간을 시작~종료 형식으로 입력하세요.')
            if hours and not ot:
                ot = str(ot_breakdown(hours, pd.Timestamp(day))['amount'])
            ot_amount(ot)
            number(meal, '작업자 일비')
            names.add(key)
            crew.append((name, hours, ot, meal))
        if not crew:
            raise ValueError('작업자 탭에서 참여 인원을 선택하세요.')
        return crew

    def apply_power_batch(self, selected, scopes):
        from site_apps.central.src.aux_equipment import equipment_catalog, names, value

        if not scopes:
            raise ValueError('반영할 항목을 선택하세요.')
        if self.editing is not None:
            raise ValueError('수정 중인 작업을 먼저 반영하세요.')
        if 'materials' in scopes and len(selected) != 1:
            raise ValueError('약품은 작업 한 건씩 반영하세요.')
        app = self.app
        crew = self.power_batch_workers() if 'workers' in scopes else None
        equipment = {}
        if 'equipment' in scopes:
            equipment = {role: text for role, text in
                         (('main', app.cb_daily_equip.get()), ('aux', value(app))) if names(text)}
            if not equipment:
                raise ValueError('검사 정보에서 주 장비 또는 보조장비를 선택하세요.')
        updates, fields = [], []
        for index in map(int, selected):
            plan = deepcopy(self.plans[index])
            data = plan['common_data']
            resources = dict(plan.get('power_resources', {}))
            for role, text in equipment.items():
                candidates, aliases = equipment_catalog(app, role, text, include_unknown=True, method=data['검사방법'])
                labels = list(dict.fromkeys(aliases.get(item, item) for item in names(text)))
                if any(label not in candidates for label in labels):
                    raise ValueError(f"{data['검사방법']} 작업에 적용할 수 없는 장비가 있습니다. 장비와 작업을 확인하세요.")
                resources[role] = labels
            if equipment and set(resources.get('main', ())).intersection(resources.get('aux', ())):
                raise ValueError('같은 장비를 주 장비와 보조장비에 중복 반영할 수 없습니다.')
            if crew is not None:
                resources['workers'] = crew
            if 'materials' in scopes:
                resources['materials'], fields = self.company_consumables(plan)
            apply_power_resources(plan, resources)
            updates.append((index, plan))
        for index, plan in updates:
            self.plans[index] = plan
        for entry in fields:
            entry.delete(0, 'end')
        self.render()
        self.tree.selection_set(selected)

    def edit(self):
        selected = self.tree.selection()
        if len(selected) != 1:
            messagebox.showinfo('작업 수정', '수정할 작업 하나를 선택하세요.')
            return
        index = int(selected[0])
        if str(self.plans[index].get('common_data', {}).get('ClientRequestID', '')).startswith(POWER_SOURCE_PREFIX):
            self.edit_power_resources(index)
            return
        data = deepcopy(self.plans[index]['editor'])
        current = self.app._get_usage_session_data()
        for key in ('date', 'site', 'company', 'travel_cost', 'meal_cost', 'vehicles', 'main_memo'):
            data[key] = current[key]
        self.restore_editor(data, index)

    def restore_editor(self, data, index):
        self.app.cb_daily_test_method.set(data['method'])
        self.app.cb_daily_test_method.event_generate('<<ComboboxSelected>>')
        self.app._set_usage_session_data(data)
        for i in range(1, 11):
            group = getattr(self.app, f'worker_group{i}', None)
            if group is not None and hasattr(group, 'ent_meal'):
                group.ent_meal.delete(0, 'end')
                group.ent_meal.insert(0, data.get('worker_meals', {}).get(str(i), ''))
        for key, value in data['ndt_vars'].items():
            getattr(self.app, key).set(value)
        for key, value in data['ndt_costs'].items():
            setattr(self.app, key, value)
        # Diameter traces may recalculate: preserve explicitly entered quantities/prices.
        for name, key in (('ent_daily_test_amount', 'amount'), ('ent_daily_unit_price', 'unit_price'),
                          ('ent_daily_test_fee', 'test_fee')):
            widget = getattr(self.app, name)
            widget.delete(0, 'end')
            widget.insert(0, data[key])
        # Method selection changes unit; restore the saved unit/equipment afterwards.
        self.app.cb_daily_unit.set(data['unit'])
        self.app.cb_daily_equip.delete(0, 'end')
        self.app.cb_daily_equip.insert(0, data['equip'])
        self.editing = index
        self.render()
        self.app.entry_canvas.yview_moveto(0)

    def edit_power_resources(self, index):
        app = self.app
        plan = self.plans[index]
        if "supervisor_group" in plan:
            self.edit_supervisor_meals(index)
            return
        saved = plan.get("power_resources", {})
        dialog = Toplevel(self)
        dialog.title("발전설비 작업자·장비")
        dialog.transient(self.winfo_toplevel())
        dialog.grab_set()
        frame = ttk.Frame(dialog, padding=10)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=plan["common_data"]["검사품명"], wraplength=680).pack(anchor="w")
        ttk.Label(frame, text="차량·주행거리·점검은 일일 사용량 화면에서 날짜·현장 공통으로 입력합니다.").pack(anchor="w", pady=4)
        tabs = ttk.Notebook(frame)
        tabs.pack(fill="both", expand=True)
        labor, equipment = (ttk.Frame(tabs, padding=8) for _ in range(2))
        for page, title in ((labor, "작업자·OT"), (equipment, "장비")):
            tabs.add(page, text=title)

        for col, label in enumerate(("작업자", "작업시간 (08:00~17:00)", "OT 금액(원)", "일비(원)")):
            ttk.Label(labor, text=label).grid(row=0, column=col, padx=4)
        workers = []
        defaults = saved.get("workers", ())
        worktimes = tuple(getattr(app, "worktimes", ()))
        calculated_times = {}
        job_date = pd.to_datetime(plan["common_data"].get("Date"), errors="coerce")

        def update_ot(fields, *, force=False):
            _, time, ot, _ = fields
            value = time.get().strip()
            key = str(time)
            if not value:
                if calculated_times.get(key):
                    ot.set("")
                    calculated_times[key] = ""
                return
            if (not force and calculated_times.get(key) == value and ot.get().strip()) or work_interval(value) is None:
                return
            if pd.isna(job_date):
                return
            from site_apps.central.src.services.ot_calculator import ot_breakdown
            amount = ot_breakdown(value, job_date)["amount"]
            ot.set(f"{amount:,}")
            calculated_times[key] = value

        def apply_first_time():
            participants = [fields for fields in workers if fields[0].get().strip()]
            if not participants or work_interval(participants[0][1].get()) is None:
                messagebox.showinfo("작업시간 일괄 적용", "첫 작업자의 작업시간을 먼저 선택하세요.", parent=dialog)
                return
            value = participants[0][1].get()
            for fields in participants:
                fields[1].set(value)
                update_ot(fields, force=True)

        for row in range(10):
            values = defaults[row] if row < len(defaults) else ("", "", "", "")
            fields = [StringVar(dialog, value=value) for value in values]
            workers.append(fields)
            if values[2]:
                calculated_times[str(fields[1])] = values[1].strip()
            ttk.Combobox(labor, textvariable=fields[0], values=tuple(app.users), width=17).grid(
                row=row + 1, column=0, padx=4, pady=2,
            )
            time_box = ttk.Combobox(labor, textvariable=fields[1], values=worktimes, width=19)
            time_box.grid(row=row + 1, column=1, padx=4, pady=2)
            for event in ("<<ComboboxSelected>>", "<FocusOut>", "<Return>"):
                time_box.bind(event, lambda _event, values=fields: update_ot(values))
            for col, var in enumerate(fields[2:], 2):
                ttk.Entry(labor, textvariable=var, width=12).grid(
                    row=row + 1, column=col, padx=4, pady=2,
                )
            if values[1] and not values[2]:
                update_ot(fields)
        ttk.Button(labor, text="첫 작업자 시간 일괄 적용", command=apply_first_time).grid(
            row=11, column=0, columnspan=4, sticky="w", padx=4, pady=(8, 2),
        )

        lists = {}
        from site_apps.central.src.aux_equipment import equipment_catalog
        method = plan["common_data"].get("검사방법", "")
        selected_equipment = {key: list(dict.fromkeys(saved.get(key, ()))) for key in ("main", "aux")}
        include_unknown = BooleanVar(dialog, value=False)
        equipment_choices, equipment_aliases, pickers = {}, {}, {}
        settings = ttk.Frame(equipment)
        settings.pack(fill="x", pady=(0, 4))
        ttk.Label(settings, text=f"검사방법 {method or '미지정'}").pack(side="left")

        def refresh_candidates():
            for role, picker in pickers.items():
                choices, aliases = equipment_catalog(
                    app, mode=role, include_unknown=include_unknown.get(), method=method,
                )
                equipment_choices[role] = choices
                equipment_aliases[role] = aliases
                picker["values"] = tuple(choices)
                if picker.get() not in choices:
                    picker.set("")

        ttk.Checkbutton(settings, text="미분류 장비도 표시", variable=include_unknown,
                        command=refresh_candidates).pack(side="right")

        def refresh_equipment(key):
            listing = lists[key]
            listing.delete(0, "end")
            for value in selected_equipment[key]:
                listing.insert("end", value)

        def add_equipment(key, picker):
            value = picker.get()
            if value not in equipment_choices[key]:
                messagebox.showinfo("장비 추가", "드롭다운에서 장비를 선택하세요.", parent=dialog)
                return
            if any(value == equipment_aliases[role].get(item, item)
                   for role, values in selected_equipment.items() for item in values):
                messagebox.showinfo("장비 중복", "이미 주 장비 또는 보조장비로 추가된 장비입니다.", parent=dialog)
                return
            selected_equipment[key].append(value)
            picker.set("")
            refresh_equipment(key)

        def remove_equipment(key):
            for selection in reversed(lists[key].curselection()):
                selected_equipment[key].pop(selection)
            refresh_equipment(key)

        for label, key in (("주 장비", "main"), ("보조장비", "aux")):
            box = ttk.LabelFrame(equipment, text=label, padding=5)
            box.pack(side="left", fill="both", expand=True, padx=4)
            bar = ttk.Frame(box)
            bar.pack(fill="x", pady=(0, 4))
            picker = ttk.Combobox(bar, state="readonly", width=26)
            pickers[key] = picker
            picker.pack(side="left", fill="x", expand=True)
            ttk.Button(bar, text="추가", width=5,
                       command=lambda role=key, combo=picker: add_equipment(role, combo)).pack(side="left", padx=(4, 0))
            ttk.Button(box, text="선택 제거", command=lambda role=key: remove_equipment(role)).pack(side="bottom", anchor="e", pady=(4, 0))
            area = ttk.Frame(box)
            area.pack(fill="both", expand=True)
            listing = Listbox(area, selectmode="extended", exportselection=False, height=10, width=36)
            scroll = ttk.Scrollbar(area, orient="vertical", command=listing.yview)
            listing.configure(yscrollcommand=scroll.set)
            scroll.pack(side="right", fill="y")
            listing.pack(side="left", fill="both", expand=True)
            lists[key] = listing
            refresh_equipment(key)
        refresh_candidates()

        def save():
            crew, names = [], set()
            try:
                for fields in workers:
                    if fields[0].get().strip() and fields[1].get().strip() and not fields[2].get().strip():
                        update_ot(fields)
                    name, hours, ot, meal = (value.get().strip() for value in fields)
                    if not any((name, hours, ot, meal)):
                        continue
                    key = re.sub(r"\s+", "", name)
                    if not key or key in names:
                        raise ValueError("작업자 이름을 입력하고 중복을 확인하세요.")
                    if (hours or ot) and work_interval(hours) is None:
                        raise ValueError(f"{name}: 작업시간을 08:00~17:00 형식으로 입력하세요.")
                    ot_amount(ot)
                    number(meal, "작업자 일비")
                    names.add(key)
                    crew.append((name, hours, ot, meal))
            except ValueError as error:
                messagebox.showwarning("작업 투입 내역", str(error), parent=dialog)
                return
            apply_power_resources(plan, dict(saved, workers=crew, **selected_equipment))
            dialog.destroy()
            self.render()
            if self.tree.exists(str(index)):
                self.tree.selection_set(str(index))

        controls = ttk.Frame(frame)
        controls.pack(fill="x", pady=(6, 0))
        ttk.Button(controls, text="취소", command=dialog.destroy).pack(side="right", padx=4)
        ttk.Button(controls, text="작업 목록에 반영", command=save).pack(side="right")

    def edit_supervisor_meals(self, index):
        plan = self.plans[index]
        resources = plan["power_resources"]
        dialog = Toplevel(self)
        dialog.title("감독일보 투입 내역")
        dialog.transient(self.winfo_toplevel())
        dialog.grab_set()
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        scope, method, day = plan["supervisor_group"]
        ttk.Label(frame, text=f"{day} · {scope} / {method}").pack(anchor="w")
        if not plan["supervisor_owner"]:
            ttk.Label(frame, text="이 공정의 투입 내역은 다른 작업에 반영됩니다.").pack(anchor="w", pady=8)
            ttk.Button(frame, text="닫기", command=dialog.destroy).pack(anchor="e")
            return
        ttk.Label(frame, text="작업자·시간·장비는 감독일보에서 수정한 뒤 다시 가져오세요.").pack(anchor="w", pady=6)
        table = ttk.Frame(frame)
        table.pack(fill="x")
        for column, label in enumerate(("작업자", "작업시간", "OT 금액(원)", "일비(원)")):
            ttk.Label(table, text=label).grid(row=0, column=column, padx=6)
        meals = []
        for row, (name, hours, ot, meal) in enumerate(resources["workers"], 1):
            for column, value in enumerate((name, hours, ot)):
                ttk.Label(table, text=value).grid(row=row, column=column, padx=6, pady=2)
            variable = StringVar(dialog, value=meal)
            ttk.Entry(table, textvariable=variable, width=12).grid(row=row, column=3, padx=6)
            meals.append(variable)
        from site_apps.central.src.power_inspection_log import EQUIPMENT_ROLES, resource_equipment_role
        equipment = "\n".join(
            f"{EQUIPMENT_ROLES[resource_equipment_role(method, name, item)]} · {name} {item['count']}대"
            for name, item in plan["supervisor_equipment"].items()
        )
        ttk.Label(frame, text=f"장비  {equipment or '미기록'}", wraplength=540).pack(anchor="w", pady=6)
        chemicals = ", ".join(f"{name} {item['quantity']} {item['unit']}"
                              for name, item in resources.get("supervisor_chemicals", {}).items())
        ttk.Label(frame, text=f"약품  {chemicals or '미기록'}", wraplength=540).pack(anchor="w", pady=(0, 6))

        def save():
            crew = []
            try:
                for worker, variable in zip(resources["workers"], meals):
                    meal = variable.get().strip()
                    number(meal, "작업자 일비")
                    crew.append((*worker[:3], meal))
            except ValueError as error:
                messagebox.showwarning("일비 입력", str(error), parent=dialog)
                return
            apply_power_resources(plan, dict(resources, workers=crew))
            dialog.destroy()
            self.render()
            self.tree.selection_set(str(index))

        ttk.Button(frame, text="일비 반영", command=save).pack(anchor="e")

    def reset_job_fields(self):
        """Leave date/site/workers/expenses/vehicles available for the next job."""
        app = self.app
        for name in ('ent_daily_test_amount', 'ent_daily_unit_price', 'ent_daily_test_fee',
                     'ent_daily_report_no', 'ent_daily_note'):
            getattr(app, name).delete(0, 'end')
        for name in ('ndt_ori_joint_var', 'ndt_ori_qty_var', 'ndt_rep_joint_var',
                     'ndt_rep_qty_var', 'ndt_rej_joint_var', 'ndt_report_pipe_var'):
            getattr(app, name).set('')
        if hasattr(app, 'ndt_rt_film_var'):
            from site_apps.central.src.services.inspection_quantity import RT_STANDARD_FILM
            app.ndt_rt_weld_type_var.set('원주')
            app.ndt_rt_weld_length_var.set('')
            app.ndt_rt_procedure_length_var.set('')
            app.ndt_rt_arrangement_var.set('')
            app.ndt_rt_film_var.set(RT_STANDARD_FILM)
        # Quantity traces can write zero while the joint fields are being cleared.
        for name in ('ent_daily_test_amount', 'ent_daily_unit_price', 'ent_daily_test_fee'):
            getattr(app, name).delete(0, 'end')
        for name in ('_last_ndt_factor', '_last_ndt_adj_qty', '_last_ndt_mat_cost',
                     '_last_ndt_lab_cost', '_last_ndt_overhead', '_last_ndt_tech'):
            setattr(app, name, 1.0 if name == '_last_ndt_factor' else 0)
        for company in getattr(app, 'ndt_company_entries', []):
            for key, widget in company.items():
                if key != '_company':
                    widget.delete(0, 'end')
        for key, widget in app.rtk_entries.items():
            if key != '총계':
                widget.delete(0, 'end')
        app.calculate_rtk_total()

    def remove(self):
        selected = {int(i) for i in self.tree.selection()}
        remaining = [plan for i, plan in enumerate(self.plans) if i not in selected]
        for index in selected:
            plan = self.plans[index]
            if plan.get("supervisor_owner"):
                replacement = next((item for item in remaining if item.get("supervisor_group") == plan["supervisor_group"]), None)
                if replacement is not None:
                    replacement["supervisor_owner"] = True
                    replacement["supervisor_equipment"] = plan["supervisor_equipment"]
                    resources = plan["power_resources"]
                    inherited = {key: resources[key] for key in ("workers", "main", "aux")}
                    inherited["supervisor_chemicals"] = resources.get("supervisor_chemicals", {})
                    apply_power_resources(replacement, dict(replacement["power_resources"], **inherited))
        for index in sorted(selected, reverse=True):
            self.plans.pop(index)
        self.editing = None
        self.render()

    def clear(self):
        self.plans.clear()
        self.editing = None
        self.render()

    def render(self):
        self.tree.delete(*self.tree.get_children())
        total = 0
        visible_chemicals = set()
        populated_columns = set()
        has_other_consumables = False
        chemicals_by_method = {
            'MT': {'형광자분', '흑색자분', '백색페인트'},
            'PT': {'침투제', '세척제', '현상제', '형광침투제'},
        }
        for i, plan in enumerate(self.plans):
            data = plan['common_data']
            pricing = plan.get('power_pricing', {})
            fee = sum(r['검사비'] for r in plan['records_to_save'])
            total += fee
            crew = participants(plan)
            names = [str(p.get(worker_fields(i)[0], '') or '').strip() for i, p in enumerate(crew, 1)]
            workers = [(name, p.get(worker_fields(i)[1], ''), p.get(worker_fields(i)[2], ''))
                       for i, (name, p) in enumerate(zip(names, crew), 1) if name]
            if self.power_inspections_enabled:
                people = f'{len(workers)}명' if workers else ''
                times = ' / '.join(dict.fromkeys(str(hours).strip() for _, hours, _ in workers if hours))
                ots = f'{sum(ot_amount(cost) for _, _, cost in workers):,.0f}원' if workers else ''
            else:
                people = ', '.join(name for name, _, _ in workers)
                times = ' / '.join(f'{name}: {hours}' for name, hours, _ in workers)
                ots = ' / '.join(f'{name}: {cost or "0"}' for name, _, cost in workers)
            resources = plan.get("power_resources")
            equipment = " / ".join(resources.get("main", ())) if resources is not None else plan.get('material_display', '')
            values = (data['검사방법'], data.get('관경(Inch)', ''),
                data['검사품명'], equipment, data['검사량'], data['Unit'],
                f"{data['단가']:,.0f}", f'{fee:,.0f}', pricing.get('note') or pricing.get('reason')
                or f"{data.get('조건1', '')} / {data.get('조건2', '')}",
                people, times, ots, data.get('보조장비', ''))
            if self.power_inspections_enabled:
                cells = power_consumable_cells(resources or {}, self.chemical_names)
                method = str(data['검사방법']).strip().upper()
                if not self.sinincheon:
                    visible_chemicals.update(chemicals_by_method.get(method, ()))
                visible_chemicals.update(name for name, cell in zip(self.chemical_names, cells) if cell)
                has_other_consumables |= bool(cells[-1])
                if self.sinincheon:
                    populated_columns.update(
                        key for key, value in zip(self.base_columns, values)
                        if value is not None and str(value).strip() not in ('', '/')
                    )
                values += cells
            self.tree.insert('', 'end', iid=str(i), values=values)
        if self.power_inspections_enabled:
            columns = tuple(key for name, key in zip(self.chemical_names, self.chemical_columns)
                            if name in visible_chemicals)
            other = ('other_consumables',) if has_other_consumables else ()
            display_columns = (
                *self.base_columns[:4], 'aux_equipment', *columns, *self.base_columns[4:-1], *other,
            )
            if self.sinincheon:
                optional = {'pipe', 'material', 'aux_equipment', 'condition', 'workers', 'times', 'ots'}
                display_columns = tuple(key for key in display_columns if key not in optional or key in populated_columns)
            self.tree['displaycolumns'] = display_columns
        suffix = ' · 수정 중: 작업 담기로 반영' if self.editing is not None else ''
        self.summary.config(text=f'{len(self.plans)}개 작업 / 검사비 {total:,.0f}원 (출장비 별도){suffix}')
        footer = getattr(self, 'footer_summary', None)
        if footer is not None:
            footer.config(text=f'{len(self.plans)}개 작업 · 검사비 합계 {total:,.0f}원 (출장비 별도)'
                          if self.plans else '목록이 비어 있으면 현재 입력 1건을 저장합니다.')
        self.app.btn_daily_save.config(text='③ 목록 전체 저장' if self.plans else '③ 현재 입력 저장', width=18)
        add_button = getattr(self.app, 'btn_daily_add', None)
        if add_button is not None:
            label = '수정 내용 반영' if self.editing is not None else '＋ 작업 목록에 추가'
            if getattr(getattr(self.app, 'site_profile', None), 'profile_id', '') == 'sinincheon':
                label += '  F8'
            add_button.config(text=label)

    def shared(self):
        app = self.app
        client_val = app.cb_daily_client.get().strip() if hasattr(app, 'cb_daily_client') else ''
        if not client_val and getattr(getattr(app, 'site_profile', None), 'site_type', '') != 'smb_general':
            client_val = '한국지역난방공사'
        shared = {'Date': app.ent_daily_date.get_date(), 'Site': resolve_daily_work_site(app),
                  '발주처': client_val,
                  '업체명': app.cb_daily_company.get().strip(),
                  '출장비': number(app.ent_daily_travel_cost.get(), '출장비'),
                  '일식': number(app.ent_daily_meal_cost.get(), '일식'),
                  'DailyMemo': app.main_memo_text.get('1.0', 'end-1c') if hasattr(app, 'main_memo_text') else ''}
        if not shared['Site']:
            raise ValueError('공통 현장명을 입력하세요.')
        boxes = list(getattr(app, 'vehicle_boxes', []))
        fixed = getattr(app, 'fixed_vehicle_widget', None)
        if fixed is not None and fixed not in boxes:
            boxes.insert(0, fixed)
        vehicle = {key: [] for key in ('차량번호', '주행거리', '차량점검', '차량비고')}
        panel = getattr(app, 'vehicle_panel', None)
        if panel is not None:
            panel.check_pending_edits()
        for box in boxes:
            if panel is not None and box in panel.sources:
                continue
            if not box.winfo_exists():
                continue
            data = box.get_data()
            values = (data.get('vehicle_info', ''), data.get('_raw_mileage', data.get('mileage', '')),
                      '|'.join(f'{k}:{v}' for k, v in data.items() if v and k not in
                               ('vehicle_info', 'mileage', 'remarks', '_raw_mileage')), data.get('remarks', ''))
            if any(values):
                for key, value in zip(vehicle, values):
                    vehicle[key].append(str(value))
        shared.update({key: ' || '.join(values) for key, values in vehicle.items()})
        return shared

    def save(self):
        if self.editing is not None:
            messagebox.showwarning('작업 수정 중', '작업 담기를 눌러 수정 내용을 반영한 뒤 저장하세요.')
            return
        try:
            shared = self.shared()
            imported = [plan['common_data'] for plan in self.plans
                        if str(plan['common_data'].get('ClientRequestID', '')).startswith(POWER_SOURCE_PREFIX)]
            if imported:
                if any(str(row['Date']) != str(shared['Date']) or row['Site'] != shared['Site'] for row in imported):
                    raise ValueError('가져온 검사일보와 공통 날짜·현장명이 다릅니다. 원래 날짜·현장을 선택해 주세요.')
                if not self.app.cb_daily_client.get().strip():
                    raise ValueError('가져온 검사 실적을 저장하려면 발주처를 선택해 주세요.')
                priced_clients = {plan.get('power_pricing', {}).get('client') for plan in self.plans}
                priced_clients.discard(None)
                if priced_clients and priced_clients != {shared['발주처']}:
                    raise ValueError('발주처가 바뀌었습니다. 검사일보에서 다시 가져와 검사비를 확인하세요.')
                existing_ids = set(self.app.daily_usage_df.get('ClientRequestID', ()))
                ids = [row['ClientRequestID'] for row in imported]
                if len(set(ids)) != len(ids) or existing_ids.intersection(ids):
                    raise ValueError('이미 등록된 검사일보 행이 있습니다. 중복 행을 목록에서 제거해 주세요.')
            if self.app.ent_daily_test_amount.get().strip():
                raise ValueError('현재 입력 중인 작업이 있습니다. 작업 담기를 눌러 목록에 추가한 뒤 저장하세요.')
            plans = combine_plans(self.plans, shared, getattr(self.app, '_calculate_ot_from_worktime', None))
            # Warn on exact repeats without deleting any existing daily/stock records.
            existing = self.app.daily_usage_df
            import pandas as pd
            keys = ('Site', '검사방법', '검사품명', 'MaterialID', '관경(Inch)', 'RT검사길이(mm)',
                    '검사구분', '회사코드', 'Usage', '단가', '조건1', '조건2')
            def signature(record):
                date = pd.to_datetime(record.get('Date'), errors='coerce')
                if pd.isna(date):
                    return None
                values = []
                for key in keys:
                    value = record.get(key, '')
                    if pd.isna(value):
                        value = ''
                    if key in ('Usage', '단가'):
                        value = float(value or 0)
                    elif key == 'MaterialID':
                        try:
                            value = float(value)
                        except (ValueError, TypeError):
                            pass
                    values.append(str(value).strip())
                return (str(date.date()),) + tuple(values)
            seen = {signature(r) for r in existing.to_dict('records')} if not existing.empty else set()
            duplicate = False
            for plan in plans:
                for record in plan['records_to_save']:
                    if str(record.get('ClientRequestID', '')).startswith(POWER_SOURCE_PREFIX):
                        continue
                    sig = signature(record)
                    duplicate |= sig in seen
                    seen.add(sig)
            if duplicate and not messagebox.askyesno('중복 작업 확인', '같은 날짜·방법·관경·수량의 작업이 있습니다. 별도 기록으로 추가 저장하시겠습니까?'):
                return
            if imported and self.app.site_profile.profile_id == "sinincheon":
                verify_power_import(plans, self.app.site_profile, shared["Date"], shared["발주처"])
            count = commit_plans(self.app, plans)
        except Exception as exc:
            messagebox.showerror('일괄 저장', str(exc))
            return
        # Persistence succeeded: never retain a retryable batch after this point.
        self.clear()
        recovery = getattr(self.app, 'daily_recovery', None)
        if recovery:
            recovery.reset()
        from site_apps.central.src.views.daily_contract_registration import offer_daily_contract_registration
        offer_daily_contract_registration(
            self.app, (plan["common_data"] for plan in plans),
            company=shared["업체명"], day=shared["Date"], trip_fee=shared["출장비"],
        )
        try:
            self.app.save_tab_config()
            self.app.clear_daily_usage_form_all(keep_date=True, keep_workers=True)
            if recovery:
                recovery.reset()
            for field in ('ent_daily_start_date', 'ent_daily_end_date'):
                widget = getattr(self.app, field)
                if (field.endswith('start_date') and shared['Date'] < widget.get_date()) or (
                        field.endswith('end_date') and shared['Date'] > widget.get_date()):
                    widget.set_date(shared['Date'])
            for method in ('update_daily_usage_view', 'update_recent_entries_view', 'refresh_inquiry_filters', 'update_stock_view'):
                getattr(self.app, method)()
        except Exception as exc:
            messagebox.showwarning('저장 완료 · 화면 갱신 확인', f'{count}건은 저장되었습니다. 화면을 다시 조회하세요.\n{exc}')
            return
        messagebox.showinfo('일괄 저장 완료', f'{len(plans)}개 작업, {count}건의 기록을 저장했습니다.')
