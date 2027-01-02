"""Build and preserve approved power-plant billing rounds."""
import os
from contextlib import contextmanager
from datetime import date
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP

from site_apps.central.src.power_inspection_log import read_rows, save_rows


def decimal(value):
    result = Decimal(str(value if value not in (None, "") else 0).replace(",", ""))
    if not result.is_finite() or result < 0:
        raise ValueError("수량과 금액은 0 이상의 유한한 숫자로 입력하세요.")
    return result


def won(value):
    return int(value.quantize(Decimal(1), rounding=ROUND_HALF_UP))


def contract_lines(contract, sections):
    result = {}
    for item in contract.get("rate_items", ()):
        scope = item.get("spec", "").strip().upper()
        method = item.get("method", "").strip().upper()
        unit = item.get("unit", "").strip().lower()
        if scope not in sections or method not in ("ECT", "UT", "MT", "PT"):
            raise ValueError("계약 단가표의 규격은 CC(1CC~4CC), 검사방법은 ECT·UT·MT·PT로 지정하세요.")
        if unit != ("본" if method == "ECT" else "m"):
            raise ValueError(f"{scope} {method} 계약 단위를 확인하세요.")
        key = (scope, method)
        if isinstance(sections, dict) and any(
            line["code"] == str(item.get("code", "")).strip().upper()
            for line in sections[scope]["items"]
        ):
            raise ValueError("품목별 계약수량은 집계표에서 조회할 수 있습니다. 회차 청구는 CC·검사법 집계 단가표가 필요합니다.")
        if key in result:
            raise ValueError(f"{scope} {method} 계약 품목이 중복됩니다.")
        if not decimal(item.get("unit_price")) or not decimal(item.get("contract_qty")):
            raise ValueError(f"{scope} {method} 계약수량과 단가를 등록하세요.")
        result[key] = item
    if not result:
        raise ValueError("거래처·계약 관리에서 CC별 확정 계약수량과 단가를 등록하세요.")
    return result


def history_totals(history):
    quantities, amounts, allocations = {}, {}, {}
    for claim in history:
        for row in claim["lines"]:
            key = (row["scope"], row["method"])
            quantities[key] = quantities.get(key, Decimal(0)) + decimal(row["quantity"])
            amounts[key] = amounts.get(key, 0) + row["amount"]
        for row in claim["sources"]:
            key = row["id"]
            allocations[key] = allocations.get(key, Decimal(0)) + decimal(row["quantity"])
    return quantities, amounts, allocations


def contract_covers(contract, day, cutoff=None):
    """Use the inspection day, not the date the client approves the claim."""
    try:
        start = date.fromisoformat(contract["start_date"]) if contract.get("start_date") else date.min
        end = date.fromisoformat(contract["end_date"]) if contract.get("end_date") else date.max
        work_day = date.fromisoformat(day)
        limit = date.fromisoformat(cutoff) if cutoff else date.max
    except (TypeError, ValueError) as exc:
        raise ValueError("계약기간과 검사일, 기준일을 YYYY-MM-DD 형식으로 확인하세요.") from exc
    if start > end:
        raise ValueError("계약 시작일이 종료일보다 늦습니다.")
    return start <= work_day <= min(end, limit)


def available_rows(linked, billed):
    result = {}
    seen = set()
    for row in linked:
        source_id = row.get("id")
        if row.get("status") != "검사완료" or not source_id:
            continue
        if source_id in seen:
            raise ValueError("원본 일보에 중복 검사 ID가 있습니다.")
        seen.add(source_id)
        available = decimal(row["settled"]) - billed.get(source_id, Decimal(0))
        if available > 0:
            result.setdefault((row["scope"], row["group"]), []).append((row, available))
    return result


def claim_candidates(rates, previous_quantities, eligible):
    """Suggest quantities within both unbilled work and registered contract limits."""
    quantities, by_item = {}, {}
    for key, rate in rates.items():
        rows = eligible.get(key, ())
        available = sum((value for _, value in rows), Decimal(0))
        remaining = max(Decimal(0), decimal(rate["contract_qty"]) - previous_quantities.get(key, Decimal(0)))
        proposed = min(available, remaining)
        if key[1] == "ECT":
            proposed = proposed.to_integral_value(rounding=ROUND_DOWN)
        quantities[key] = proposed
        for row, value in rows:
            quantity = min(proposed, value)
            if not quantity:
                break
            item_key = (key[0], row["code"])
            by_item[item_key] = by_item.get(item_key, Decimal(0)) + quantity
            proposed -= quantity
    return quantities, by_item


def build_claim(contract, client, sections, history, linked, approved, cutoff, insurance=0, expense=0,
                other_contract_sources=(), closed_scopes=()):
    rates = contract_lines(contract, sections)
    old_qty, old_amount, old_sources = history_totals(history)
    eligible = available_rows((row for row in linked if row.get("id") not in other_contract_sources
                               and contract_covers(contract, row["day"], cutoff)), old_sources)
    lines, sources = [], []
    if history and cutoff < history[-1]["cutoff"]:
        raise ValueError("기준일은 직전 확정 회차 기준일 이후여야 합니다.")
    if set(old_qty) - set(rates):
        raise ValueError("기존 청구에 사용한 CC·검사법 계약 품목이 단가표에 없습니다.")
    if set(approved) - set(rates):
        raise ValueError("확정 계약에 등록되지 않은 품목입니다.")
    for (scope, method), rate in rates.items():
        key = (scope, method)
        quantity = decimal(approved.get(key))
        if scope in closed_scopes:
            if quantity:
                raise ValueError(f"{scope}는 준공 마감돼 새로 청구할 수 없습니다.")
            continue
        previous = old_qty.get(key, Decimal(0))
        contract_qty = decimal(rate["contract_qty"])
        if method == "ECT" and quantity != quantity.to_integral_value():
            raise ValueError(f"{scope} ECT 승인량은 정수 본수로 입력하세요.")
        if quantity and previous + quantity > contract_qty:
            raise ValueError(f"{scope} {method} 금회 승인량이 계약 잔량을 초과합니다.")
        candidates = eligible.get(key, ())
        if quantity > sum((available for _, available in candidates), Decimal(0)):
            raise ValueError(f"{scope} {method} 금회 승인량이 완료된 미청구 일보 환산량을 초과합니다.")
        price = decimal(rate["unit_price"])
        amount = won(quantity * price)
        lines.append(dict(scope=scope, method=method, code=rate["code"], name=rate["name"],
                          unit=rate["unit"], unit_price=str(price), contract_qty=str(contract_qty),
                          previous_qty=str(previous), previous_amount=old_amount.get(key, 0),
                          quantity=str(quantity), amount=amount))
        remaining = quantity
        for row, available in candidates:
            take = min(remaining, available)
            if not take:
                break
            sources.append(dict(id=row["id"], day=row["day"], scope=scope, method=row["method"],
                                code=row["code"], item=row.get("item", ""), location=row.get("location", ""),
                                quantity=str(take), unit=rate["unit"], evidence=row.get("correction", "")))
            remaining -= take
    insurance, expense = decimal(insurance), decimal(expense)
    if any(value != value.to_integral_value() for value in (insurance, expense)):
        raise ValueError("공제료와 기타경비는 원 단위 정수로 입력하세요.")
    insurance, expense = int(insurance), int(expense)
    supply = sum(row["amount"] for row in lines) + insurance + expense
    if not supply and not sources:
        raise ValueError("금회 승인수량 또는 정산할 경비를 입력하세요.")
    vat = won(Decimal(supply) / 10)
    return dict(round_no=len(history) + 1, cutoff=cutoff, contract=contract, client=client,
                lines=lines, sources=sources, insurance=insurance, expense=expense,
                supply=supply, vat=vat, total=supply + vat)


@contextmanager
def claim_lock(path):
    lock = path.with_suffix(".lock")
    try:
        descriptor = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError as error:
        raise ValueError("다른 창에서 기성 회차를 저장 중입니다. 다시 조회해 주세요.") from error
    try:
        os.close(descriptor)
        yield
    finally:
        lock.unlink(missing_ok=True)


def append_claim(path, expected_history, claim, *, recheck=None):
    with claim_lock(path.with_name("power_claims.json")):
        if recheck is not None and recheck() != claim:
            raise ValueError("확인 중 기성 근거가 변경되었습니다. 다시 조회해 주세요.")
        history = read_claim_history(path)
        if history != expected_history:
            raise ValueError("기성 회차가 변경되었습니다. 다시 조회한 뒤 저장하세요.")
        if other_claim_source_ids(path).intersection(row["id"] for row in claim["sources"]):
            raise ValueError("다른 계약에서 이미 청구한 일보가 있습니다. 다시 조회해 주세요.")
        save_rows(path, history + [claim])


def read_claim_history(path):
    history = read_rows(path)
    if not isinstance(history, list) or any(not isinstance(row, dict) or row.get("round_no") != number
                                           for number, row in enumerate(history, 1)):
        raise ValueError("저장된 기성 회차 형식을 확인해 주세요.")
    return history


def other_claim_source_ids(path):
    return {row["id"] for other in path.parent.glob("power_claims_*.json") if other != path
            for claim in read_claim_history(other) for row in claim["sources"]}


def export_claim(claim, path):
    from tempfile import TemporaryDirectory
    from pathlib import Path
    from .power_print import print_table
    from .smb_output import save_new_workbook
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from site_apps.central.src.services.flexible_billing_service import export_flexible_billing_excel

    lines = []
    for row in claim["lines"]:
        prev, curr, plan = (decimal(row[key]) for key in ("previous_qty", "quantity", "contract_qty"))
        lines.append(dict(code=row["code"], name=row["name"], method=row["method"], spec=row["scope"],
                          unit=row["unit"], unit_price=float(decimal(row["unit_price"])),
                          contract_qty=float(plan), prev_qty=float(prev), curr_qty=float(curr),
                          total_qty=float(prev + curr), remain_qty=float(plan - prev - curr),
                          progress_pct=float((prev + curr) * 100 / plan), base_amount=row["amount"],
                          trip_fee=0, lump_sum=0, line_total=row["amount"]))
    for key, name in (("insurance", "손해배상공제료"), ("expense", "기타경비")):
        if amount := claim[key]:
            lines.append(dict(code=key, name=name, method="", spec="", unit="식", unit_price=amount,
                              contract_qty=0, prev_qty=0, curr_qty=1, total_qty=1, remain_qty=0,
                              progress_pct=0, base_amount=amount, trip_fee=0, lump_sum=0, line_total=amount))
    result = dict(lines=lines, supply_total=claim["supply"], vat_total=claim["vat"], grand_total=claim["total"])
    with TemporaryDirectory() as folder:
        draft = Path(folder) / "claim.xlsx"
        export_flexible_billing_excel(claim["contract"], claim["client"], result, str(draft),
                                      period_label=f"{claim['cutoff']} 기준", round_no=claim["round_no"])
        book = load_workbook(draft)
    detail = book["기성·거래내역"]
    for col, title in ((17, "전회 누계금액"), (18, "누계금액"), (19, "계약금액"), (20, "계약 잔액")):
        detail.cell(1, col, title)
    widths = (9, 15, 7, 6, 6, 10, 10, 10, 10, 10, 10, 8, 13, 9, 9, 13, 13, 13, 13, 13)
    for index, width in enumerate(widths, 1):
        detail.column_dimensions[get_column_letter(index)].width = width
    # The generic form duplicates the amount in M and P when N/O are zero.
    # Keep P visible because it also holds the final supply total.
    if all(not line["trip_fee"] and not line["lump_sum"] for line in lines):
        for column in ("M", "N", "O"):
            detail.column_dimensions[column].hidden = True
        detail["P1"] = "금회금액"
    for row_index, row in enumerate(claim["lines"], 2):
        for col in range(7, 12):
            detail.cell(row_index, col).number_format = "#,##0" if row["unit"] == "본" else "#,##0.000###"
        contract_amount = won(decimal(row["unit_price"]) * decimal(row["contract_qty"]))
        amounts = (row["previous_amount"], row["previous_amount"] + row["amount"], contract_amount,
                   contract_amount - row["previous_amount"] - row["amount"])
        for col, amount in enumerate(amounts, 17):
            detail.cell(row_index, col, amount).number_format = "#,##0"
    source = book.create_sheet("일보 근거")
    source.append(["검사일", "CC", "항목코드", "검사방법", "검사항목", "검사 위치", "금회 청구량", "단위", "환산 근거", "원본 ID"])
    for row in claim["sources"]:
        source.append([row["day"], row["scope"], row["code"], row["method"], row["item"], row["location"],
                       float(decimal(row["quantity"])), row["unit"], row["evidence"], row["id"]])
        source.cell(source.max_row, 7).number_format = "#,##0" if row["unit"] == "본" else "#,##0.000###"
    for col, width in enumerate((14, 8, 11, 10, 22, 20, 13, 8, 36, 23), 1):
        source.column_dimensions[get_column_letter(col)].width = width
    for sheet in (detail, source):
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        sheet.freeze_panes = "A2"
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
    for row in book["청구서(요약)"].iter_rows():
        for cell in row:
            if cell.data_type == "f":
                cell.data_type = "s"
    try:
        print_table(book["청구서(요약)"], header=None, landscape=False)
        for sheet in (detail, source):
            print_table(sheet)
        save_new_workbook(book, path)
    finally:
        book.close()
