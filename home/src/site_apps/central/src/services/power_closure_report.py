"""Shinincheon completion workbook and archived settlement inputs."""
import json
import os
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook

from site_apps.central.src.site_profile import get_profiles_root


MODE = "CLOSURE"
SHEET = "준공검사 보고서"
METHODS = ("ECT", "UT", "MT", "PT")
NEW_SCOPES = ("1CC", "3CC", "4CC")
INPUT_CELLS = (
    "B6", "B7", "B9", "B11", "B13", "B17", "F7", "G7", "F8", "G8", "F13", "G13",
    *(f"{column}{row}" for row in range(27, 32) for column in "CDEFK"),
)


def enabled(profile):
    return profile.profile_id == "sinincheon" and profile.is_tab_enabled("ndt_report")


def load_closures(profile):
    folder = Path(get_profiles_root(), profile.profile_id)
    archive = folder / "inspection_closures.json"
    closed = json.loads(archive.read_text(encoding="utf-8")) if archive.is_file() else {}
    if enabled(profile):
        for scope in NEW_SCOPES:
            path = _confirmation_path(profile, scope)
            if path.is_file():
                closed[scope] = json.loads(path.read_text(encoding="utf-8"))
    return closed


def _confirmation_path(profile, scope):
    return Path(get_profiles_root(), profile.profile_id, "data", f"closure_confirmation_{scope}.json")


def closure_draft(profile, scope, cutoff, contract):
    from site_apps.central.src.power_billing_view import compare_daily_inspections, design_path, display_contract_lines, load_dated_rows
    from site_apps.central.src.services.power_billing_claims import contract_covers, decimal, won
    from site_apps.central.src.site_profile import get_power_report_data_dir

    if not enabled(profile) or scope not in NEW_SCOPES:
        raise ValueError("신인천 1·3·4CC에서만 일보 누계를 불러올 수 있습니다.")
    design = json.loads(design_path(profile).read_text(encoding="utf-8"))
    dated = load_dated_rows(get_power_report_data_dir(profile), profile.profile_id, cutoff)
    from site_apps.central.src.power_inspection_log import inspection_scope

    scoped = [(day, row) for day, row in dated if inspection_scope(row) == scope and contract_covers(contract, day)]
    completed = [(day, row) for day, row in scoped if row.get("status") == "검사완료"]
    totals, linked, pending = compare_daily_inspections(design, completed)
    groups, _ = display_contract_lines(contract, design["sections"])
    draft = {}
    for method in METHODS:
        qty = totals.get((scope, method), Decimal(0))
        rate = groups.get((scope, method))
        entry = {"quantity": format(qty, "f")}
        if rate:
            unit_price = decimal(rate["unit_price"])
            contract_qty = decimal(rate["contract_qty"])
            entry.update(rate=format(unit_price, "f"), contract_qty=format(contract_qty, "f"),
                         change=str(won((qty - contract_qty) * unit_price)))
        draft[method] = entry
    skipped = sum(row.get("status") not in ("검사완료", "미시행", "제외") for _, row in scoped)
    unclassified = sum(not inspection_scope(row) and row.get("status") == "검사완료" for _, row in dated)
    return draft, len(linked), skipped, unclassified, pending


def load_reports(profile):
    if not enabled(profile):
        return {}
    folder = Path(get_profiles_root(), profile.profile_id)
    closed = load_closures(profile)
    snapshots = json.loads((folder / "closure_report_inputs.json").read_text(encoding="utf-8"))
    snapshots.update({scope: row["report_cells"] for scope, row in closed.items() if "report_cells" in row})
    return {scope: (closed[scope], cells) for scope, cells in snapshots.items() if scope in closed}


def confirm_closure(profile, scope, fields, approval):
    if not enabled(profile) or scope not in NEW_SCOPES:
        raise ValueError("신인천 1·3·4CC에서만 신규 준공 확정을 할 수 있습니다.")
    if not approval.strip():
        raise ValueError("승인 문서번호 또는 정산 근거를 입력하세요.")
    archive, baseline = load_reports(profile)["2CC"]
    cells = {key: baseline[key] for key in ("B6", "B7", "B9")}
    for key in ("B11", "B13", "B17"):
        cells[key] = date.fromisoformat(fields[key]).isoformat()
    if cells["B17"] < cells["B13"]:
        raise ValueError("준공검사일은 실준공일 이후여야 합니다.")

    def amount(key, *, signed=False, integer=False):
        try:
            value = Decimal(fields[key].replace(",", "").strip())
        except (InvalidOperation, KeyError) as error:
            raise ValueError(f"{key} 입력란의 수량 또는 금액을 확인하세요.") from error
        if not value.is_finite() or (not signed and value < 0) or (integer and value != value.to_integral_value()):
            raise ValueError(f"{key} 입력란의 수량 또는 금액을 확인하세요.")
        cells[key] = int(value) if integer else float(value)
        return format(value, "f")

    for key in ("F7", "G7", "F8", "G8", "F13", "G13", "F31"):
        amount(key, signed=key in {"F8", "G8", "F31"}, integer=True)
    quantities = {}
    for row, method in enumerate(METHODS, 27):
        amount(f"C{row}", integer=method == "ECT")
        quantities[method] = amount(f"D{row}", integer=method == "ECT")
        amount(f"K{row}", integer=True)
        cells[f"E{row}"] = cells[f"K{row}"]
        amount(f"F{row}", signed=True, integer=True)
    supply = cells["F7"] + cells["F8"] - cells["F13"]
    vat = cells["G7"] + cells["G8"] - cells["G13"]
    if min(supply, vat) < 0:
        raise ValueError("전회 지급액을 차감한 금회 공급가액·부가세는 0 이상이어야 합니다.")
    record = {"contract_no": archive["contract_no"], "inspection_date": cells["B17"],
              "supply": supply, "vat": vat, "total": supply + vat, "quantities": quantities,
              "source": approval.strip(), "report_cells": cells}
    path = _confirmation_path(profile, scope)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = None
    try:
        with NamedTemporaryFile(dir=path.parent, mode="w", encoding="utf-8", delete=False) as stream:
            temp_path = Path(stream.name)
            json.dump(record, stream, ensure_ascii=False, indent=2)
        os.link(temp_path, path)
    except FileExistsError as error:
        raise ValueError("이미 확정된 호기입니다. 새로고침해 준공 내역을 확인하세요.") from error
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def build_blank_template(source, target):
    workbook = load_workbook(source, keep_links=False)
    try:
        sheet = workbook[SHEET]
        for address in (*INPUT_CELLS, "G24", "I32"):
            sheet[address] = None
        for address in ("A15", "C15"):
            # These labels are preserved rather than treated as historical amounts.
            if sheet[address].data_type != "s":
                raise ValueError("준공보고서의 과표·세액 배치를 확인해 주세요.")
        sheet["F15"] = "=F10-F13"
        sheet["G15"] = "=G10-G13"
        workbook.save(target)
    finally:
        workbook.close()


def write_report(template, target, closure, cells):
    if Path(template).resolve() == Path(target).resolve():
        raise ValueError("등록 양식과 다른 파일에 저장하세요.")
    workbook = load_workbook(template, keep_links=False)
    try:
        sheet = workbook[SHEET]
        if sheet["A3"].value is None or sheet["D26"].value != "시공량" or sheet["F15"].data_type != "f":
            raise ValueError("신인천 준공검사 보고서 양식의 입력 위치를 확인하세요.")
        if closure["contract_no"] not in str(cells["B7"]):
            raise ValueError("준공 기록과 보고서 계약번호가 다릅니다.")
        if cells["F7"] + cells["F8"] - cells["F13"] != closure["supply"]:
            raise ValueError("준공 공급가액과 보고서 금회지불액이 다릅니다.")
        if cells["G7"] + cells["G8"] - cells["G13"] != closure["vat"]:
            raise ValueError("준공 부가세와 보고서 금회지불액이 다릅니다.")
        for address in INPUT_CELLS:
            sheet[address] = cells.get(address)
        if "report_cells" in closure:
            for address in ("B11", "B13", "B17"):
                sheet[address] = date.fromisoformat(cells[address])
                sheet[address].number_format = "yyyy-mm-dd"
        for row, method in enumerate(METHODS, 27):
            sheet[f"D{row}"] = float(closure["quantities"][method])
        sheet["G24"] = None
        sheet["I32"] = None
        from .smb_output import save_new_workbook
        save_new_workbook(workbook, target)
    finally:
        workbook.close()
