import json
import os
import re
from shutil import copyfile
from datetime import date as calendar_date
from decimal import Decimal, DecimalException, InvalidOperation
from pathlib import Path
from tempfile import NamedTemporaryFile
from uuid import NAMESPACE_URL, uuid4, uuid5
from tkinter import BooleanVar, Canvas, StringVar, Text, Toplevel, filedialog, messagebox, ttk

from tkcalendar import DateEntry

from site_apps.central.src.inspection_conversion import calculate_rule
from site_apps.central.src.method_catalog import classify
from site_apps.central.src.services.ot_calculator import ot_breakdown
from site_apps.central.src.site_profile import get_power_report_data_dir, get_profiles_root


REPORT_FIELDS = (
    ("scope", "CC(호기)"), ("part", "설비 파트"), ("method", "검사방법"), ("item", "검사항목"),
    ("location", "설비 번호·세부 위치"), ("quantity", "금일 검사량"), ("unit", "단위"),
    ("status", "진행 상태"), ("result", "판정·결과"), ("follow_up", "후속조치"),
)
SETTLEMENT_FIELDS = (
    ("measured", "정산용 실측량"), ("measured_unit", "실측 단위"),
    ("correction", "환산·보정 근거"), ("settled", "정산물량"), ("settled_unit", "정산 단위"),
)
FIELDS = REPORT_FIELDS + SETTLEMENT_FIELDS
UNITS = ("본", "개소", "개", "m", "㎡")
STATUSES = ("검사완료", "판독 중", "일부 시행", "미시행", "제외", "재검")
RESULT_OPTIONS = ("특이 지시 없음", "지시 확인", "합격", "불합격", "판정 보류", "해당 없음")
FOLLOW_UP_OPTIONS = ("없음", "판독 후 보고", "추가검사 예정", "보수 요청", "보수 후 재검 예정", "재검 완료")
SUPERVISOR_FIELDS = (
    ("issues", "특이사항·조치 상태 (담당 / 기한 포함)"),
    ("plan", "명일 작업계획 (호기 / 설비 / 물량 / 착수 조건)"),
)
STATUS_SUGGESTIONS = {
    "판독 중": (("판정 보류",), ("판독 후 보고",)),
    "일부 시행": (("판정 보류",), ("잔여 검사 예정", "추가검사 예정")),
    "미시행": (("해당 없음",), ("미시행 사유 기록", "검사 재개 예정")),
    "제외": (("해당 없음",), ("검사 제외 사유 기록",)),
    "재검": (("특이 지시 없음", "지시 확인"), ("재검 완료", "보수 후 재검 예정")),
}


def catalog_path(profile):
    return Path(get_profiles_root(), profile.profile_id, "power_inspection_items.json")


def settlement_hold(row):
    if row.get("status") == "재검":
        return "재검 · 계약상 청구 근거 확인 필요"
    return "" if row.get("status") == "검사완료" else "검사완료 전"


def inspection_scope(row):
    return (row.get("scope") or (row.get("design_ref") or {}).get("scope")
            or (row.get("conversion") or {}).get("scope") or "")


EQUIPMENT_GROUP = re.compile(
    r"#\s*(\d+(?:\s*(?:,|·|/|~|～|및)\s*#?\s*\d+)+)"
    r"(?:\s*(G\s*/?\s*T|S\s*/?\s*T|HRSG)\b)?", re.IGNORECASE
)


def inspection_equipment_choices(item):
    if not item or not (match := EQUIPMENT_GROUP.search(item["name"])):
        return ()
    numbers = [int(value) for value in re.findall(r"\d+", match[1])]
    if re.search(r"[~～]", match[1]):
        if len(numbers) != 2 or not 0 <= numbers[1] - numbers[0] <= 16:
            return ()
        numbers = list(range(numbers[0], numbers[1] + 1))
    kind = re.sub(r"[^A-Z]", "", (match[2] or item.get("part", "")).upper())
    suffix = f" {kind}" if kind in ("GT", "ST", "HRSG") else ""
    return tuple(f"#{number}{suffix}" for number in dict.fromkeys(numbers))


def inspection_location(item, rule=None, inputs=None, equipment=""):
    name = item["name"].strip()
    if group := EQUIPMENT_GROUP.search(name):
        if equipment not in inspection_equipment_choices(item):
            return ""
        name = name[:group.start()] + equipment + " · " + name[group.end():].lstrip()
    name = re.sub(r"\s*(?:ECT|PAUT|UT|MT|PT)\s*검사\s*$", "", name).strip()
    if not rule or not inputs:
        return name
    groups = []
    for address, value in inputs.items():
        if not Decimal(value):
            continue
        label = rule["fields"][address]
        if " / " in label:
            group = label.split(" / ", 1)[0]
            if group and group not in groups:
                groups.append(group)
    return f"{name} · {', '.join(groups)}" if groups else name


DESIGN_PARTS = {
    "ST": "증기터빈(ST)", "GT": "가스터빈(GT)", "HRSG": "배열회수보일러(HRSG)",
    "전기": "전기설비", "B/L 공용": "B/L 공용설비",
}


REVIEW_BASES = ("승인 실측 길이 적용", "승인 환산계수 적용")
REVIEW_REASONS = {
    "MT-04": "Bucket 수와 설계 산출면적 불일치",
    "MT-15": "Bucket 수와 설계 산출면적 불일치",
    "MT-16": "부분 검사 시 적용할 길이 기준 확인",
    "PT-07": "부분 검사 시 적용할 길이 기준 확인",
    "PT-06": "검사개소 0일 때 최소길이 0.5 m 적용 여부 확인",
}


def reviewed_length(basis, measured, unit, factor=""):
    if basis not in REVIEW_BASES or unit not in UNITS:
        raise ValueError("환산 기준과 실측 단위를 선택해 주세요.")
    if basis == REVIEW_BASES[0] and unit != "m":
        raise ValueError("승인 실측 길이는 실측 단위를 m로 선택해 주세요.")
    value = Decimal(measured)
    multiplier = Decimal(factor) if basis == REVIEW_BASES[1] else Decimal(1)
    if not value.is_finite() or value < 0 or not multiplier.is_finite() or multiplier <= 0:
        raise ValueError("실측량은 0 이상, 승인 계수는 0보다 큰 값이어야 합니다.")
    return format((value * multiplier).normalize(), "f")


def conversion_inputs(rule, entered):
    inputs = dict.fromkeys(rule["fields"], "0") | entered
    by_sheet_row = {}
    for address, label in rule["fields"].items():
        number = Decimal(inputs[address])
        if not number.is_finite() or number < 0 or number != number.to_integral_value():
            raise ValueError("수량·면·횟수는 0 이상의 정수로 입력해 주세요.")
        row = address.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")
        by_sheet_row.setdefault(row, []).append((number, label))
    for row in by_sheet_row.values():
        if not any(value for value, _ in row):
            continue
        primary_counts = []
        for value, label in row:
            header = label.rsplit(" / ", 1)[-1]
            if any(word in header for word in ("검사면", "검사횟수", "총호기수")) and not value:
                raise ValueError(f"{label} 값을 입력해 주세요.")
            if any(word in header for word in ("수량", "검사개소", "Bucket 수")) and "불가" not in header:
                primary_counts.append(value)
        if primary_counts and not any(primary_counts):
            raise ValueError(f"{row[0][1].rsplit(' / ', 1)[0]}의 검사 수량을 입력해 주세요.")
        tube_counts = {label.rsplit(" / ", 1)[-1].split()[0]: value for value, label in row}
        tube_total = tube_counts.get("Tube수량", tube_counts.get("수량"))
        if rule["unit"] == "본" and tube_total is not None and tube_counts.get("Plugging", 0) > tube_total:
            raise ValueError("검사 제외 본수가 대상 튜브 수보다 많습니다.")
    total = calculate_rule(rule, inputs)
    if not entered or total <= 0:
        raise ValueError("환산 결과가 0 이하입니다. 검사 수량과 면·횟수를 확인해 주세요.")
    return format(total.normalize(), "f")


def design_quantity_text(value):
    return f"{Decimal(str(value)):,.6f}".rstrip("0").rstrip(".")


def design_group_quantities(rule, groups):
    """Only show row contributions when they reconcile to the source total."""
    zero = dict.fromkeys(rule["fields"], 0)
    defaults = rule.get("defaults", {})
    try:
        contributions = {
            group: calculate_rule(rule, zero | {address: defaults[address] for address, _ in fields})
            for group, fields in groups.items()
        }
        if abs(sum(contributions.values()) - Decimal(str(rule["expected"]))) <= Decimal("0.00000001"):
            return contributions
    except (KeyError, ValueError, DecimalException, SyntaxError, TypeError):
        pass
    return {}


def open_conversion_editor(parent, design, rules, previous, apply):
    dialog = Toplevel(parent)
    dialog.title("설계서 기준 물량 환산")
    dialog.transient(parent.winfo_toplevel())
    dialog.grab_set()
    dialog.geometry("850x620")
    frame = ttk.Frame(dialog, padding=12)
    frame.pack(fill="both", expand=True)
    scope = StringVar(dialog, value=previous.get("scope", ""))
    item_key = StringVar(dialog)
    selectors = ttk.Frame(frame)
    selectors.pack(fill="x")
    ttk.Label(selectors, text="호기").pack(side="left")
    scope_box = ttk.Combobox(selectors, textvariable=scope, values=tuple(design["sections"]), state="readonly", width=8)
    scope_box.pack(side="left", padx=6)
    item_box = ttk.Combobox(selectors, textvariable=item_key, state="readonly")
    item_box.pack(side="left", fill="x", expand=True)
    info = StringVar(dialog)
    ttk.Label(frame, textvariable=info, wraplength=800).pack(anchor="w", pady=8)
    result = StringVar(dialog)
    footer = ttk.Frame(frame)
    footer.pack(side="bottom", fill="x", pady=(8, 0))
    ttk.Label(footer, textvariable=result, wraplength=545).pack(side="left", fill="x", expand=True)
    grid = ttk.Frame(frame)
    grid.pack(fill="both", expand=True)
    canvas = Canvas(grid, highlightthickness=0)
    scroll = ttk.Scrollbar(grid, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)
    fields_frame = ttk.Frame(canvas)
    sheet_window = canvas.create_window((0, 0), window=fields_frame, anchor="nw")
    fields_frame.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda event: canvas.itemconfigure(sheet_window, width=event.width))
    fields_frame.columnconfigure(0, weight=1)
    fields = {}
    items = {}

    def current():
        item = items.get(item_key.get())
        return item, rules.get(scope.get(), {}).get(item["code"]) if item else None

    def show_fields(_event=None):
        for child in fields_frame.winfo_children():
            child.destroy()
        fields.clear()
        canvas.yview_moveto(0)
        result.set("")
        item, rule = current()
        apply_button.state(["disabled"])
        link_button.state(["!disabled"] if item else ["disabled"])
        if not item:
            info.set("호기와 검사항목을 선택해 주세요.")
            return
        if not rule or "review" in rule:
            info.set(f"확인 필요 · {rule['review'] if rule else '검증된 산식 없음'}. "
                     "일보에서 확인된 정산물량과 근거를 직접 입력해 주세요.")
            return
        info.set(f"출처 {rule['sheet'].strip()}!{rule['output']} · 설계 기준 {rule['expected']:g} {rule['unit']}\n"
                 "금일 검사한 구분만 입력하세요. 공란은 0으로 계산합니다.")
        ttk.Label(fields_frame, text="세부 구분·입력 항목").grid(row=0, column=0, sticky="w")
        ttk.Label(fields_frame, text="설계 기준").grid(row=0, column=1, padx=8)
        ttk.Label(fields_frame, text="금일 입력").grid(row=0, column=2, padx=8)
        same_source = previous.get("scope") == scope.get() and previous.get("code") == item["code"]
        for index, (address, label) in enumerate(rule["fields"].items(), 1):
            var = StringVar(dialog, value=previous.get("inputs", {}).get(address, "") if same_source else "")
            fields[address] = var
            ttk.Label(fields_frame, text=f"{label} ({address})", wraplength=560).grid(row=index, column=0, sticky="w", pady=2)
            ttk.Label(fields_frame, text=str(rule["defaults"][address])).grid(row=index, column=1, sticky="e", padx=8)
            entry = ttk.Entry(fields_frame, textvariable=var, width=12)
            entry.grid(row=index, column=2, padx=8, pady=2)
        apply_button.state(["!disabled"])

    def show_items(_event=None):
        items.clear()
        for item in design["sections"].get(scope.get(), {}).get("items", ()):
            items[f"{item['code']} · {item['name']}"] = item
        item_box["values"] = tuple(items)
        selection = next((label for label, item in items.items()
                          if scope.get() == previous.get("scope") and item["code"] == previous.get("code")), "")
        item_key.set(selection)
        show_fields()

    def finish():
        item, rule = current()
        try:
            entered = {address: var.get().strip() for address, var in fields.items() if var.get().strip()}
            result_qty = conversion_inputs(rule, entered)
        except (ValueError, DecimalException, SyntaxError) as error:
            result.set(str(error) if isinstance(error, ValueError) else "입력값이나 산식을 확인해 주세요.")
            return
        apply(scope.get(), item, rule, entered, result_qty)
        dialog.destroy()

    def link_item():
        item, _ = current()
        if item:
            apply(scope.get(), item, None, {}, "")
            dialog.destroy()

    link_button = ttk.Button(footer, text="항목만 연결", command=link_item)
    link_button.pack(side="right", padx=6)
    apply_button = ttk.Button(footer, text="환산하여 일보에 적용", command=finish)
    apply_button.pack(side="right")
    scope_box.bind("<<ComboboxSelected>>", show_items)
    item_box.bind("<<ComboboxSelected>>", show_fields)
    show_items()


def read_rows(path):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return []


def saved_report_dates(data_dir, day=None):
    result = set()
    for prefix in ("power_inspection", "power_resource_usage", "power_supervision"):
        paths = (data_dir / f"{prefix}_{day}.json",) if day else data_dir.glob(f"{prefix}_????-??-??.json")
        for path in paths:
            try:
                report_day = calendar_date.fromisoformat(path.stem.rsplit("_", 1)[1])
                entries = read_rows(path)
                if not isinstance(entries, list):
                    continue
                if prefix == "power_supervision":
                    recorded = any(isinstance(entry, dict) and any(entry.get(key) for key, _ in SUPERVISOR_FIELDS)
                                   for entry in entries)
                else:
                    recorded = any(isinstance(entry, dict) and entry for entry in entries)
                if recorded:
                    result.add(report_day)
            except (OSError, ValueError):
                continue
    return result


def read_inspections(path, profile_id):
    rows = read_rows(path)
    for index, row in enumerate(rows):
        if not row.get("id"):
            identity = json.dumps(row, sort_keys=True, ensure_ascii=False)
            row["id"] = uuid5(NAMESPACE_URL, f"{profile_id}/{path.stem}/{index}/{identity}").hex
    return rows


def save_rows(path, rows):
    temp_path = None
    try:
        with NamedTemporaryFile(dir=path.parent, mode="w", encoding="utf-8", delete=False) as stream:
            temp_path = Path(stream.name)
            json.dump(rows, stream, ensure_ascii=False, indent=2)
        os.replace(temp_path, path)
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def contract_progress(design, data_dir, date, rows):
    from .power_billing_view import compare_daily_inspections
    sections = design.get("sections", {})
    scopes = [scope for scope in sections if any(inspection_scope(row) == scope for row in rows)]
    units = {"ECT": "본", "UT": "m", "MT": "m", "PT": "m"}
    totals = {
        (scope, group): [round(Decimal(str(quantity)), 10), Decimal(0), Decimal(0)]
        for scope in scopes for group, quantity in sections[scope]["qty"].items()
        if group in units
    }
    omitted = 0

    def add(entries, index):
        nonlocal omitted
        selected = [(date, row) for row in entries if inspection_scope(row) in scopes]
        _, linked, pending = compare_daily_inspections(design, selected)
        omitted += len(pending)
        for row in linked:
            key = (row["scope"], row["group"])
            if key not in totals:
                omitted += 1
                continue
            totals[key][index] += Decimal(str(row["settled"]))

    for previous in data_dir.glob("power_inspection_????-??-??.json"):
        if previous.stem.removeprefix("power_inspection_") < date:
            add(read_rows(previous), 1)
    add(rows, 2)
    summary = []
    for (scope, group), (planned, prior, today) in totals.items():
        cumulative = prior + today
        summary.append((scope, group, units[group], planned, prior, today, cumulative,
                        planned - cumulative, cumulative / planned if planned else None))
    return summary, omitted


def export_rows(path, title, date, rows, *, design=None, data_dir=None, resource_usage=None, supervision=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    rows = list(rows)
    progress, omitted = contract_progress(design, data_dir, date, rows) if design and data_dir is not None else ([], 0)
    book = Workbook()
    for index, (name, fields) in enumerate((("감독일보", REPORT_FIELDS), ("정산 근거", REPORT_FIELDS[:5] + SETTLEMENT_FIELDS))):
        if index == 1 and supervision is not None:
            fields += (("status", "진행 상태"), ("settlement_hold", "정산 보류 사유"))
        if index == 0 and progress:
            fields = fields[:7] + (("converted_quantity", "금일 환산량"),) + fields[7:]
        if index == 0 and supervision is not None:
            fields += (("evidence", "증빙번호"),)
        sheet = book.active if index == 0 else book.create_sheet()
        sheet.title = name
        header_row = 2
        if index == 0:
            header_row = 5
            last_col = get_column_letter(len(fields) + 1)
            sheet.merge_cells(f"A1:{last_col}1")
            sheet.merge_cells("A2:G2")
            sheet.merge_cells("H2:J2")
            sheet.merge_cells("A3:J3")
            confirmation_border = Border(**{
                edge: Side(style="thin", color="24466A")
                for edge in ("left", "right", "top", "bottom")
            })
            for confirmation_row in (2, 3):
                cell = sheet.cell(confirmation_row, 11)
                cell.border = confirmation_border
                if last_col != "K":
                    sheet.merge_cells(f"K{confirmation_row}:{last_col}{confirmation_row}")
            sheet["K2"] = "감독 확인"
            sheet["A1"] = "비파괴검사 감독일보"
            sheet["A2"] = f"용역명  {title}"
            sheet["H2"] = f"검사일  {date}"
            completed = sum(row.get("status") == "검사완료" for row in rows)
            sheet["A3"] = f"금일 기록 {len(rows)}건    ·    검사완료 {completed}건"
            if supervision is not None:
                exceptions = sum(row.get("status") == "재검" or row.get("result") in ("지시 확인", "불합격")
                                 for row in rows)
                pending = sum(row.get("status") in ("판독 중", "일부 시행", "미시행") or
                              row.get("result") == "판정 보류" or
                              row.get("follow_up") not in (None, "", "없음", "재검 완료") for row in rows)
                sheet["A3"].value += f"    ·    이상·재검 {exceptions}건    ·    미결 검사행 {pending}건"
                sheet["K3"] = " / ".join(filter(None, (supervision.get("reviewer"), supervision.get("review_date"))))
            if progress:
                sheet.merge_cells(f"A5:{last_col}5")
                sheet["A5"] = "1. 호기별 계약 설계량 및 누계"
                for col, label in enumerate(("CC(호기)", "검사방법", "단위", "계약 설계량", "전일 누계",
                                             "금일 환산량", "총누계", "잔여량", "진도율"), 1):
                    cell = sheet.cell(6, col, label)
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="24466A")
                sheet.row_dimensions[6].height = 30
                for values in progress:
                    sheet.append(values)
                    for cell in sheet[sheet.max_row][3:8]:
                        cell.number_format = "#,##0" if values[2] == "본" else "#,##0.0000"
                    sheet.cell(sheet.max_row, 9).number_format = "0.00%"
                if omitted:
                    note_row = sheet.max_row + 1
                    sheet.merge_cells(f"A{note_row}:{last_col}{note_row}")
                    sheet.cell(note_row, 1, f"재검·미완료 또는 정산 근거 확인이 필요한 기록 {omitted}건은 계약 누계에서 제외했습니다.")
                detail_row = sheet.max_row + 2
                sheet.merge_cells(f"A{detail_row}:{last_col}{detail_row}")
                sheet.cell(detail_row, 1, "2. 금일 검사 상세")
                for section_row in (5, detail_row):
                    sheet.cell(section_row, 1).font = Font(bold=True, color="24466A", size=12)
                    sheet.row_dimensions[section_row].height = 22
                header_row = detail_row + 1
        else:
            sheet.append([title, date])
        sheet.cell(header_row, 1, "번호")
        for col, (_, label) in enumerate(fields, 2):
            sheet.cell(header_row, col, label)
        for number, row in enumerate(rows, 1):
            values = []
            for key, _ in fields:
                if key == "scope":
                    value = inspection_scope(row)
                elif key == "settlement_hold":
                    value = settlement_hold(row)
                elif key == "converted_quantity":
                    value = f"{row['settled']} {row['settled_unit']}" if row.get("settled") and row.get("settled_unit") else ""
                else:
                    value = row.get(key, "")
                if value and key in {"quantity", "measured", "settled"}:
                    value = Decimal(value)
                values.append(value)
            sheet.append([number, *values])
        for column in sheet.iter_cols():
            for cell in column:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for cell in sheet[header_row]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="24466A")
        for col, (key, _) in enumerate(fields, 2):
            sheet.column_dimensions[get_column_letter(col)].width = (
                30 if key in {"part", "item", "location", "result", "follow_up", "correction"} else 15
            )
        sheet.freeze_panes = f"B{header_row + 1}"
        last_col = get_column_letter(len(fields) + 1)
        sheet.auto_filter.ref = f"A{header_row}:{last_col}{sheet.max_row}"
        if index == 0:
            sheet.sheet_view.showGridLines = False
            if progress:
                for cell in sheet[6][:9]:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            sheet["A1"].font = Font(size=20, bold=True, color="24466A")
            sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
            sheet["A3"].font = Font(bold=True, color="24466A")
            sheet["A3"].fill = PatternFill("solid", fgColor="E8F0F7")
            sheet["K2"].alignment = Alignment(horizontal="center", vertical="center")
            sheet["K2"].font = Font(bold=True, color="24466A")
            sheet["K2"].fill = PatternFill("solid", fgColor="E8F0F7")
            for row_number, height in ((1, 34), (2, 28), (3, 32), (4, 8), (header_row, 32)):
                sheet.row_dimensions[row_number].height = height
            for cell in sheet[header_row]:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
            widths = (12, 14, 18, 16, 32, 34, 16, 11, 14, 16, 21)
            if progress:
                widths = (*widths[:7], 17, 16, *widths[8:])
            for col, width in enumerate(widths, 1):
                sheet.column_dimensions[get_column_letter(col)].width = width
            if supervision is not None:
                sheet.column_dimensions[last_col].width = 23
            for cells in sheet.iter_rows(min_row=header_row + 1, max_row=sheet.max_row):
                for cell in cells:
                    if cell.row % 2 == 1:
                        cell.fill = PatternFill("solid", fgColor="F1F5F9")
                    key = fields[cell.column - 2][0] if cell.column > 1 else "number"
                    if key in {"number", "scope", "method", "quantity", "unit", "converted_quantity", "status", "result"}:
                        cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
                    if key in {"quantity", "converted_quantity", "status", "result"}:
                        cell.font = Font(bold=True, color="24466A")
            sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
            sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
            sheet.page_setup.fitToWidth = 1
            sheet.page_setup.fitToHeight = 0
            sheet.sheet_properties.pageSetUpPr.fitToPage = True
            sheet.print_title_rows = f"{header_row}:{header_row}"
            if resource_usage is not None:
                section_row = sheet.max_row + 2
                sheet.merge_cells(f"A{section_row}:{last_col}{section_row}")
                section = sheet.cell(section_row, 1, "3. 공정별 투입인원 · 약품 · 장비 사용 내역" if progress
                                     else "공정별 투입인원 · 약품 · 장비 사용 내역")
                section.font = Font(bold=True, color="24466A", size=12)
                usage = {(row["scope"], row["method"]): row for row in resource_usage}
                groups = sorted({(inspection_scope(row), row.get("method", "")) for row in rows} | usage.keys())
                table = [("호기 / 공정", "투입인원", "약품 사용", "장비 사용")]
                for scope, method in groups:
                    entry = usage.get((scope, method), {})
                    table.append((f"{scope} / {method}", *(resource_value(entry, key) or "미기록" for key in RESOURCE_FIELDS)))
                for row_number, values in enumerate(table, section_row + 1):
                    sheet.row_dimensions[row_number].height = 26 if row_number == section_row + 1 else 42
                    for (first, last), value in zip((("A", "B"), ("C", "E"), ("F", "H"), ("I", last_col)), values):
                        cell = sheet[f"{first}{row_number}"]
                        cell.border = confirmation_border
                        sheet.merge_cells(f"{first}{row_number}:{last}{row_number}")
                        cell.value = value
                        cell.data_type = "s"
                        cell.alignment = Alignment(vertical="center", wrap_text=True)
                        if row_number == section_row + 1:
                            cell.font = Font(bold=True, color="FFFFFF")
                            cell.fill = PatternFill("solid", fgColor="24466A")
            if supervision is not None:
                sections = (
                    ("금일 환산량 산출 근거", "\n".join(
                        f"{number}. {row.get('correction') or '미기록'}"
                        for number, row in enumerate(rows, 1) if row.get("settled")
                    )),
                    ("특이사항·미결 조치", supervision.get("issues", "")),
                    ("명일 작업계획", supervision.get("plan", "")),
                    ("감독 의견", supervision.get("review_note", "")),
                )
                for label, value in sections:
                    row_number = sheet.max_row + 1
                    for row_index, contents in ((row_number, label), (row_number + 1, value or "미기록")):
                        sheet.merge_cells(f"A{row_index}:{last_col}{row_index}")
                        cell = sheet.cell(row_index, 1, contents)
                        cell.data_type = "s"
                        cell.alignment = Alignment(vertical="top", wrap_text=True)
                        if row_index == row_number:
                            cell.font = Font(bold=True, color="24466A")
                        else:
                            lines = sum(max(1, (len(line) + 79) // 80) for line in contents.splitlines())
                            sheet.row_dimensions[row_index].height = min(409, max(24, 18 * lines))
            sheet.print_area = f"A1:{last_col}{sheet.max_row}"
            sheet.print_options.horizontalCentered = True
        if supervision is not None:
            from .services.power_print import print_table
            if index == 0:
                widths = (10, 11, 13, 12, 22, 24, 13, 9, 13, 14, 17)
                if progress:
                    widths = (*widths[:7], 13, *widths[7:])
                widths = (*widths, 16)
            else:
                widths = (7, 9, 12, 10, 18, 18, 12, 8, 28, 12, 9, 10, 18)
            for col, width in enumerate(widths, 1):
                sheet.column_dimensions[get_column_letter(col)].width = width
            print_table(sheet, header=header_row)
    try:
        if supervision is not None:
            from .services.smb_output import save_new_workbook
            save_new_workbook(book, path)
        else:
            book.save(path)
    finally:
        book.close()


RESOURCE_FIELDS = ("personnel", "chemicals", "equipment")
CHEMICAL_CATEGORIES = {
    "MT": ("백색페인트", "흑색자분", "형광자분"),
    "PT": ("세척제", "침투제", "현상제", "형광침투제"),
}
EQUIPMENT_ROLES = {"main": "주 장비", "aux": "보조장비", "": "구분 확인"}
DEFAULT_RESOURCE_EQUIPMENT = {
    ("ECT", "main"): ("와전류탐상기",),
    ("UT", "main"): ("초음파탐상기",),
    ("PAUT", "main"): ("PAUT 탐상기",),
    ("PAUT", "aux"): ("스캐너",),
    ("MT", "main"): ("요크",),
    ("MT", "aux"): ("자외선등", "자외선 강도계"),
    ("PT", "aux"): ("자외선등", "자외선 강도계", "조도계"),
}


def resource_equipment_choices(method, role, catalog):
    registered = catalog(method, role) if catalog is not None else ()
    return tuple(registered) or DEFAULT_RESOURCE_EQUIPMENT.get((method, role), ())


def resource_equipment_role(method, name, item):
    if item.get("role") in ("main", "aux"):
        return item["role"]
    methods, role = classify(name)
    if method in methods and role in ("main", "aux"):
        return role
    return "main" if method == "ECT" and name == "와전류탐상기" else ""


def resource_value(entry, key):
    text = entry.get(key, "")
    if key == "personnel":
        people = entry.get("personnel_items", ())
        if people:
            regular = sum(Decimal(person["hours"]) for person in people)
            overtime = sum(Decimal(person.get("ot_hours") or "0") for person in people)
            details = ", ".join(
                f"{person['name']} {person.get('worktime') or (person['hours'] + '시간')}" +
                ((f" (OT {person['ot_hours']}시간 포함)" if person.get("worktime")
                  else f" + OT {person['ot_hours']}시간") if person.get("ot_hours") else "")
                for person in people
            )
            total = format(round(regular + overtime, 2).normalize(), "f")
            overtime_note = f" · OT {format(overtime.normalize(), 'f')}인시 포함" if overtime else ""
            return ", ".join(filter(None, (f"{len(people)}명 · {total}인시{overtime_note} ({details})", text)))
    if key == "chemicals":
        items = [f"{name} {item['quantity']} {item['unit']}"
                 + (f" ({item['manufacturer']})" if item.get("manufacturer") else "")
                 for name, item in entry.get("chemical_items", {}).items()]
        return ", ".join(filter(None, (*items, text)))
    if key == "equipment":
        items = []
        for name, item in entry.get("equipment_items", {}).items():
            role = resource_equipment_role(entry.get("method", ""), name, item)
            usage = f"{EQUIPMENT_ROLES[role]} · {name} {item['count']}대"
            if item.get("hours"):
                usage += f" ({item['hours']}시간)"
            items.append(usage)
        return ", ".join(filter(None, (*items, text)))
    return text


def personnel_work_hours(worktime, overtime):
    match = re.fullmatch(r"(\d{1,2}):(\d{2})\s*~\s*(익일\s*)?(\d{1,2}):(\d{2})", worktime)
    if match is None:
        return Decimal(worktime or "0"), ""
    start_hour, start_minute, end_hour, end_minute = (int(match[index]) for index in (1, 2, 4, 5))
    if start_hour > 23 or end_hour > 24 or max(start_minute, end_minute) > 59 or (end_hour == 24 and end_minute):
        raise ValueError("잘못된 작업시간 범위입니다.")
    start = 60 * start_hour + start_minute
    end = 60 * end_hour + end_minute
    if match[3] or end < start:
        end += 24 * 60
    if not 0 < end - start <= 24 * 60:
        raise ValueError("잘못된 작업시간 범위입니다.")
    return Decimal(end - start) / 60 - overtime, worktime


def resource_processes(design, rows, saved):
    groups = dict.fromkeys(
        (scope, item["method"])
        for scope, section in (design or {}).get("sections", {}).items()
        for item in section.get("items", ()) if item.get("method")
    )
    for row in (*rows, *saved):
        scope, method = inspection_scope(row), row.get("method")
        if scope and method:
            groups.setdefault((scope, method))
    return list(groups)


def edit_resource_usage(parent, usage_path, rows, *, date, design=None, worker_names=(), worktimes=(),
                        equipment_choices=None, selected_group=None, on_saved=None):
    try:
        saved = read_rows(usage_path)
    except (OSError, ValueError) as error:
        messagebox.showerror("투입·사용 내역", str(error), parent=parent)
        return
    groups = resource_processes(design, rows, saved)
    if not groups:
        messagebox.showinfo("투입·사용 내역", "선택할 설계 공정이나 저장된 검사 내역이 없습니다.", parent=parent)
        return
    dialog = Toplevel(parent)
    dialog.title("공정별 투입·사용 내역")
    dialog.transient(parent)
    dialog.grab_set()
    form = ttk.Frame(dialog, padding=12)
    form.pack(fill="both", expand=True)
    selector = ttk.Combobox(form, state="readonly", values=[f"{scope} / {method}" for scope, method in groups])
    selector.grid(row=0, column=1, sticky="ew")
    ttk.Label(form, text="호기 / 검사공정").grid(row=0, column=0, sticky="w")
    fields = {key: StringVar(dialog) for key in RESOURCE_FIELDS}
    for index, (key, label) in enumerate(zip(RESOURCE_FIELDS, (
        "투입인원 메모", "약품 메모 (LOT·기타·미사용)", "장비 메모 (관리번호·기타·미사용)",
    )), 1):
        ttk.Label(form, text=label).grid(row=index, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=fields[key], width=48).grid(row=index, column=1, sticky="ew")
    chemical_panel = ttk.LabelFrame(form, text="분류별 약품 사용량", padding=6)
    chemical_panel.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
    chemical_fields = {}
    equipment_panel = ttk.LabelFrame(form, text="공정별 장비 사용", padding=6)
    equipment_panel.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(6, 0))
    equipment_fields = {}
    equipment_rows = ttk.Frame(equipment_panel)
    equipment_rows.grid(row=2, column=0, columnspan=3, sticky="ew")

    def load_equipment(method, items):
        equipment_fields.clear()
        for widget in equipment_panel.winfo_children():
            if widget is not equipment_rows:
                widget.destroy()

        def render():
            for widget in equipment_rows.winfo_children():
                widget.destroy()
            for column, title in enumerate(("장비", "구분", "대수")):
                ttk.Label(equipment_rows, text=title).grid(row=0, column=column, sticky="w", padx=4)
            for row, (name, (item, role, count)) in enumerate(equipment_fields.items(), 1):
                ttk.Label(equipment_rows, text=name).grid(row=row, column=0, sticky="w", padx=4)
                if item.get("_needs_role"):
                    ttk.Combobox(equipment_rows, textvariable=role, values=tuple(EQUIPMENT_ROLES.values()),
                                 state="readonly", width=10).grid(row=row, column=1, padx=4)
                else:
                    ttk.Label(equipment_rows, textvariable=role).grid(row=row, column=1, sticky="w", padx=4)
                ttk.Entry(equipment_rows, textvariable=count, width=8).grid(row=row, column=2, padx=4, pady=2)
                ttk.Button(equipment_rows, text="제거", command=lambda name=name: remove_equipment(name)).grid(row=row, column=3)

        def remove_equipment(name):
            del equipment_fields[name]
            render()

        def add_equipment(picker, role):
            name = picker.get()
            if not name:
                return
            if any(name.casefold() == existing.casefold() for existing in equipment_fields):
                messagebox.showinfo("장비 사용", "이미 추가된 장비입니다. 목록에서 대수를 수정하세요.", parent=dialog)
                return
            equipment_fields[name] = ({}, StringVar(dialog, value=EQUIPMENT_ROLES[role]), StringVar(dialog, value="1"))
            picker.set("")
            render()

        for row, role in enumerate(("main", "aux")):
            ttk.Label(equipment_panel, text=EQUIPMENT_ROLES[role]).grid(row=row, column=0, sticky="w", padx=4)
            choices = resource_equipment_choices(method, role, equipment_choices)
            picker = ttk.Combobox(equipment_panel, values=choices,
                                  state="readonly" if choices else "disabled", width=36)
            if choices:
                picker.current(0)
            else:
                picker.set("등록 장비 없음")
            picker.grid(row=row, column=1, sticky="ew", padx=4, pady=2)
            ttk.Button(equipment_panel, text="추가", state="normal" if choices else "disabled",
                       command=lambda p=picker, r=role: add_equipment(p, r)).grid(row=row, column=2)
        for name, item in items.items():
            role = resource_equipment_role(method, name, item)
            equipment_fields[name] = ({**item, "_needs_role": not role}, StringVar(dialog, value=EQUIPMENT_ROLES[role]),
                                      StringVar(dialog, value=item["count"]))
        render()
    personnel_panel = ttk.LabelFrame(form, text="작업자별 투입시간", padding=6)
    personnel_panel.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
    chemical_panel.grid_configure(row=5)
    equipment_panel.grid_configure(row=6)
    personnel_fields = []

    def add_person(person=None):
        person = person or {}
        name = StringVar(dialog, value=person.get("name", ""))
        hours = StringVar(dialog, value=person.get("worktime") or person.get("hours", ""))
        overtime = StringVar(dialog, value=person.get("ot_hours", ""))
        row_number = len(personnel_fields) + 1
        ttk.Combobox(personnel_panel, textvariable=name, values=("", *worker_names), width=24).grid(row=row_number, column=0, padx=4, pady=2)
        worktime_input = ttk.Combobox(personnel_panel, textvariable=hours, values=("", *worktimes), width=20)
        worktime_input.grid(row=row_number, column=1, padx=4, pady=2)
        ttk.Entry(personnel_panel, textvariable=overtime, width=12).grid(row=row_number, column=2, padx=4, pady=2)
        previous_worktime = hours.get().strip()

        def update_overtime(_event=None):
            nonlocal previous_worktime
            worktime = hours.get().strip()
            if worktime == previous_worktime:
                return
            previous_worktime = worktime
            try:
                _, time_range = personnel_work_hours(worktime, Decimal(0))
            except (InvalidOperation, ValueError):
                return
            if time_range:
                minutes = round(ot_breakdown(time_range, date)["hours"] * 60)
                overtime.set(format((Decimal(minutes) / 60).normalize(), "f"))

        worktime_input.bind("<<ComboboxSelected>>", update_overtime)
        worktime_input.bind("<FocusOut>", update_overtime)
        personnel_fields.append((name, hours, overtime, update_overtime))

    def load(_event=None):
        scope, method = groups[selector.current()]
        entry = next((item for item in saved if (item["scope"], item["method"]) == (scope, method)), {})
        for key, variable in fields.items():
            variable.set(entry.get(key, ""))
        for widget in personnel_panel.winfo_children():
            widget.destroy()
        personnel_fields.clear()
        ttk.Label(personnel_panel, text="작업자").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(personnel_panel, text="작업시간").grid(row=0, column=1, sticky="w", padx=4)
        ttk.Label(personnel_panel, text="OT (시간)").grid(row=0, column=2, sticky="w", padx=4)
        ttk.Button(personnel_panel, text="작업자 추가", command=add_person).grid(row=0, column=3, padx=4)
        for person in entry.get("personnel_items") or [{}]:
            add_person(person)
        load_chemicals(method, entry.get("chemical_items", {}))
        load_equipment(method, entry.get("equipment_items", {}))

    def load_chemicals(method, saved_items):
        for widget in chemical_panel.winfo_children():
            widget.destroy()
        chemical_fields.clear()
        names = dict.fromkeys((*CHEMICAL_CATEGORIES.get(method, ()), *saved_items))
        if not names:
            chemical_panel.grid_remove()
            return
        chemical_panel.grid()
        for column, label in enumerate(("약품", "사용량", "단위", "제조사")):
            ttk.Label(chemical_panel, text=label).grid(row=0, column=column, sticky="w", padx=4)
        for index, name in enumerate(names, 1):
            item = saved_items.get(name, {})
            quantity = StringVar(dialog, value=item.get("quantity", ""))
            saved_unit = item.get("unit") or "CAN"
            unit = StringVar(dialog, value="CAN" if saved_unit == "캔" else saved_unit)
            manufacturer = StringVar(dialog, value=item.get("manufacturer", ""))
            chemical_fields[name] = quantity, unit, manufacturer
            ttk.Label(chemical_panel, text=name).grid(row=index, column=0, sticky="w", padx=4)
            ttk.Entry(chemical_panel, textvariable=quantity, width=16).grid(row=index, column=1, padx=4, pady=2)
            choices = tuple(dict.fromkeys(("CAN", "L", "mL", unit.get())))
            ttk.Combobox(chemical_panel, textvariable=unit, values=choices, state="readonly", width=8).grid(
                row=index, column=2, sticky="w", padx=4
            )
            makers = tuple(dict.fromkeys(("", "NAWOO", "GSCHEM", manufacturer.get())))
            ttk.Combobox(chemical_panel, textvariable=manufacturer, values=makers, state="readonly", width=12).grid(
                row=index, column=3, sticky="w", padx=4
            )

    def save():
        scope, method = groups[selector.current()]
        entry = {key: variable.get().strip() for key, variable in fields.items()}
        people = []
        names = set()
        for name_var, hours_var, overtime_var, update_overtime in personnel_fields:
            update_overtime()
            name, hours, overtime = (var.get().strip() for var in (name_var, hours_var, overtime_var))
            if not name and not hours and not overtime:
                continue
            try:
                overtime_amount = Decimal(overtime or "0")
                regular_amount, worktime = personnel_work_hours(hours, overtime_amount)
                amounts = (regular_amount, overtime_amount)
                if not name or any(not amount.is_finite() or amount < 0 for amount in amounts) or not sum(amounts):
                    raise ValueError
            except (InvalidOperation, ValueError):
                messagebox.showwarning("작업자별 투입시간", "작업자 이름과 시간대 또는 시간 수를 입력해 주세요. 시간대를 선택한 경우 OT는 그 시간대 안의 시간만 입력해 주세요.", parent=dialog)
                return
            if name in names:
                messagebox.showwarning("작업자별 투입시간", f"{name}의 작업시간을 한 줄로 합쳐 주세요.", parent=dialog)
                return
            names.add(name)
            person = {"name": name, "hours": format(regular_amount.normalize(), "f")}
            if worktime:
                person["worktime"] = worktime
            if amounts[1]:
                person["ot_hours"] = overtime
            people.append(person)
        if people:
            entry["personnel_items"] = people
        chemical_items = {}
        for name, (quantity_var, unit_var, manufacturer_var) in chemical_fields.items():
            quantity, unit = quantity_var.get().strip(), unit_var.get()
            if not quantity:
                continue
            try:
                amount = Decimal(quantity)
                if not amount.is_finite() or amount <= 0:
                    raise ValueError
            except (InvalidOperation, ValueError):
                messagebox.showwarning("약품 사용량", f"{name}의 사용량은 0보다 큰 숫자로 입력해 주세요.", parent=dialog)
                return
            chemical_items[name] = {"quantity": quantity, "unit": unit}
            if manufacturer_var.get():
                chemical_items[name]["manufacturer"] = manufacturer_var.get()
        if chemical_items:
            entry["chemical_items"] = chemical_items
        equipment_items = {}
        for name, (item, role_var, count_var) in equipment_fields.items():
            try:
                count_value = int(count_var.get().strip())
                if count_value <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("장비 사용", f"{name}의 대수는 1 이상의 정수로 입력해 주세요.", parent=dialog)
                return
            role = next(key for key, label in EQUIPMENT_ROLES.items() if label == role_var.get())
            equipment_items[name] = {"count": count_value, "role": role}
            if "hours" in item:
                equipment_items[name]["hours"] = item["hours"]
        if equipment_items:
            entry["equipment_items"] = equipment_items
        updated = [item for item in saved if (item["scope"], item["method"]) != (scope, method)]
        if any(entry.values()):
            updated.append({"scope": scope, "method": method, **entry})
        try:
            if read_rows(usage_path) != saved:
                raise ValueError("다른 창에서 사용 내역을 변경했습니다. 창을 다시 열어 주세요.")
            save_rows(usage_path, updated)
        except (OSError, ValueError) as error:
            messagebox.showerror("투입·사용 내역 저장", str(error), parent=dialog)
            return
        dialog.destroy()
        if on_saved is not None:
            on_saved((scope, method))

    selector.bind("<<ComboboxSelected>>", load)
    selector.current(groups.index(selected_group) if selected_group in groups else 0)
    load()
    ttk.Button(form, text="선택 공정 저장", command=save).grid(row=7, column=1, sticky="e", pady=(8, 0))
    ttk.Label(form, text="작업 시간대를 바꾸면 OT를 자동 입력합니다. OT는 시작~종료 시간에 포함됩니다.",
              wraplength=450).grid(row=7, column=0, sticky="w", pady=(8, 0))


def summarize_rows(data_dir, day, current_rows, scope=None):
    totals = {}

    def add(rows, index):
        for row in rows:
            if scope and inspection_scope(row) != scope:
                continue
            if row.get("status") in ("미시행", "제외") or not row.get("quantity"):
                continue
            key = (row["method"], row["unit"])
            totals.setdefault(key, [Decimal(0), Decimal(0)])[index] += Decimal(row["quantity"])

    for path in data_dir.glob("power_inspection_????-??-??.json"):
        file_day = path.stem.removeprefix("power_inspection_")
        if file_day < day:
            add(read_rows(path), 0)
    add(current_rows, 1)
    return totals


class PowerInspectionLogTab(ttk.Frame):
    def __init__(self, parent, profile, *, worker_names=tuple, worktimes=tuple, equipment_choices=None):
        super().__init__(parent)
        build_power_inspection_log(self, profile, worker_names=worker_names, worktimes=worktimes,
                                   equipment_choices=equipment_choices)


class InlineConversion(ttk.LabelFrame):
    def __init__(self, parent, on_change):
        super().__init__(parent, text="환산 입력", padding=5)
        self.on_change = on_change
        self.signature = None
        self.rule = None
        self.fields = {}
        self.groups = {}
        self.group_quantities = {}
        self.group_previews = {}
        self.design_message = StringVar(self)
        self.message = StringVar(self)
        ttk.Label(self, textvariable=self.design_message).pack(anchor="w")
        bar = ttk.Frame(self)
        bar.pack(fill="x")
        ttk.Label(bar, textvariable=self.message, wraplength=820).pack(side="left", fill="x", expand=True)
        self.toggle = ttk.Button(bar, text="입력칸 접기", command=self.toggle_fields)
        self.toggle.pack(side="right")
        self.body = ttk.Frame(self)
        self.body.pack(fill="x")
        self.picker = ttk.Combobox(self.body, width=55, state="readonly")
        self.picker.pack(side="left", anchor="n")
        ttk.Button(self.body, text="검사 구분 추가", command=self.add_group).pack(side="left", anchor="n", padx=4)
        scroll_area = ttk.Frame(self.body)
        scroll_area.pack(side="left", fill="x", expand=True)
        self.canvas = Canvas(scroll_area, height=80, highlightthickness=0)
        scroll = ttk.Scrollbar(scroll_area, orient="vertical", command=self.canvas.yview)
        scroll.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.canvas.pack(side="left", fill="x", expand=True)
        self.entries = ttk.Frame(self.canvas)
        embedded = self.canvas.create_window((0, 0), window=self.entries, anchor="nw")
        self.entries.bind("<Configure>", lambda _event: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda event: self.canvas.itemconfigure(embedded, width=event.width))

    def toggle_fields(self):
        if self.body.winfo_manager():
            self.body.pack_forget()
            self.toggle.configure(text="입력칸 펼치기")
        else:
            self.body.pack(fill="x")
            self.toggle.configure(text="입력칸 접기")

    def configure_rule(self, signature, rule, previous=None, force=False, item=None):
        if signature == self.signature and not force:
            return
        self.signature, self.rule = signature, rule
        for child in self.entries.winfo_children():
            child.destroy()
        self.fields.clear()
        self.groups.clear()
        self.group_quantities.clear()
        self.group_previews.clear()
        self.design_message.set("")
        self.picker.set("")
        self.picker["values"] = ()
        self.button_mode(False)
        if not signature:
            self.message.set("설계 검사항목을 선택하면 환산 입력이 표시됩니다.")
            return
        if item:
            unit = "본" if item["group"] == "ECT" else "m"
            self.design_message.set(f"{item['code']} 전체 설계량  {design_quantity_text(item['qty'])} {unit}")
        if not rule or "review" in rule:
            self.message.set("확인 필요 · 정산물량과 근거를 직접 입력해 주세요.")
            return
        if len(rule["fields"]) == 1:
            address, source_label = next(iter(rule["fields"].items()))
            header = source_label.rsplit(" / ", 1)[-1]
            self.design_message.set(f"{self.design_message.get()}  ·  설계 {header} {rule['defaults'][address]}")
            self.message.set("금일 검사량을 입력하면 설계서 산식으로 환산합니다.")
            return
        by_row = {}
        for address, label in rule["fields"].items():
            by_row.setdefault(address.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"), []).append((address, label))
        for line, fields in by_row.items():
            label = fields[0][1].rsplit(" / ", 1)[0]
            if label == fields[0][1]:
                label = f"세부 구분 {line}"
            self.groups[f"{label} ({line}행)"] = fields
        quantities = design_group_quantities(rule, self.groups)
        if quantities:
            groups = {}
            for label, fields in self.groups.items():
                quantity = quantities[label]
                display = f"{label} · 설계 {design_quantity_text(quantity)} {rule['unit']}"
                groups[display] = fields
                self.group_quantities[display] = quantity
            self.groups = groups
        self.button_mode(True)
        self.message.set("오늘 검사한 세부 구분만 추가하세요. 접어도 계산에 포함됩니다.")
        for label, fields in self.groups.items():
            if previous and any(address in previous for address, _ in fields):
                self.picker.set(label)
                self.add_group(previous)
        self.refresh_choices()

    def button_mode(self, visible):
        if visible:
            if not self.body.winfo_manager():
                self.body.pack(fill="x")
            if not self.toggle.winfo_manager():
                self.toggle.pack(side="right")
            self.toggle.configure(text="입력칸 접기")
        else:
            self.body.pack_forget()
            self.toggle.pack_forget()

    def refresh_choices(self):
        choices = tuple(label for label, fields in self.groups.items() if fields[0][0] not in self.fields)
        self.picker["values"] = choices
        self.picker.set(choices[0] if choices else "")

    def add_group(self, previous=None):
        label = self.picker.get()
        fields = self.groups.get(label)
        if not fields or fields[0][0] in self.fields:
            return
        frame = ttk.LabelFrame(self.entries, text=label, padding=4)
        frame.pack(fill="x", pady=(0, 3))

        def remove():
            for address, _ in fields:
                self.fields.pop(address)
            self.group_previews.pop(label, None)
            frame.destroy()
            self.refresh_choices()
            self.on_change()

        ttk.Button(frame, text="제거", command=remove).pack(side="right")
        if label in self.group_quantities:
            preview = StringVar(self, value="금일 환산 —")
            self.group_previews[label] = preview
            ttk.Label(frame, textvariable=preview).pack(side="right", padx=5)
        for address, source_label in fields:
            var = StringVar(self, value=previous.get(address, "") if previous else "")
            self.fields[address] = var
            field_label = source_label.rsplit(" / ", 1)[-1]
            default = self.rule["defaults"].get(address)
            ttk.Label(frame, text=f"{field_label} (설계 {default})").pack(side="left", padx=(3, 2))
            ttk.Entry(frame, textvariable=var, width=7).pack(side="left", padx=(0, 4))
            var.trace_add("write", lambda *_: self.on_change())
        self.refresh_choices()
        self.update_group_previews()

    def update_group_previews(self):
        for label, preview in self.group_previews.items():
            group_inputs = {address: self.fields[address].get().strip()
                            for address, _ in self.groups[label] if self.fields[address].get().strip()}
            try:
                quantity = conversion_inputs(self.rule, group_inputs) if group_inputs else None
            except (ValueError, DecimalException, SyntaxError):
                quantity = None
            preview.set(f"금일 환산 {design_quantity_text(quantity)} {self.rule['unit']}" if quantity else "금일 환산 —")

    def entered(self, quantity):
        if not self.rule or "review" in self.rule:
            return {}
        if len(self.rule["fields"]) == 1:
            return {next(iter(self.rule["fields"])): quantity} if quantity else {}
        return {key: value.get().strip() for key, value in self.fields.items() if value.get().strip()}


def build_power_inspection_log(window, profile, *, worker_names=tuple, worktimes=tuple, equipment_choices=None):
    date = calendar_date.today().isoformat()
    try:
        catalog = json.loads(catalog_path(profile).read_text(encoding="utf-8"))
        data_dir = get_power_report_data_dir(profile)
        path = data_dir / f"power_inspection_{date}.json"
        rows = read_inspections(path, profile.profile_id)
        profile_root = catalog_path(profile).parent
        design_path = profile_root / "inspection_design.json"
        rules_path = profile_root / "inspection_conversion.json"
        design = json.loads(design_path.read_text(encoding="utf-8")) if rules_path.is_file() else None
        rules = json.loads(rules_path.read_text(encoding="utf-8")) if design is not None else {}
        scopes = (design or {}).get("sections", {})
        design_items = {}
        for scope, section in scopes.items():
            for item in section["items"]:
                part = DESIGN_PARTS.get(item["part"], item["part"])
                label = f"{item['code']} · {item['name']}"
                design_items.setdefault(scope, {}).setdefault(part, {})[label] = item
    except (OSError, ValueError) as error:
        ttk.Label(window, text=f"발전소 검사일보를 열 수 없습니다. {error}").pack(anchor="w", padx=12, pady=12)
        return

    toolbar = ttk.Frame(window, padding=(12, 8))
    toolbar.pack(fill="x")
    ttk.Label(toolbar, text="검사일자").pack(side="left", padx=(0, 6))
    date_entry = DateEntry(toolbar, date_pattern="yyyy-mm-dd", state="readonly", width=12)
    date_entry.pack(side="left")
    saved_calendar = date_entry._calendar if profile.profile_id == "sinincheon" else None
    saved_date_events = {}
    if saved_calendar is not None:
        saved_calendar.tag_config("saved_report", background="#C9EBD8", foreground="#164C35")
        ttk.Label(toolbar, text="■ 저장된 일보", foreground="#24704F").pack(side="left", padx=(8, 0))

        for report_day in sorted(saved_report_dates(data_dir)):
            saved_date_events[report_day] = saved_calendar.calevent_create(report_day, "저장된 일보", "saved_report")
    panes = ttk.PanedWindow(window, orient="horizontal")
    panes.pack(fill="both", expand=True, padx=8, pady=(0, 8))
    left = ttk.LabelFrame(panes, text="작업 물량 및 누계", padding=8)
    panel = ttk.LabelFrame(panes, text="발전소 비파괴검사 내역", padding=8)
    panes.add(left, weight=1)
    panes.add(panel, weight=3)
    if profile.profile_id == "sinincheon":
        sidebar = left
        background = ttk.Style(sidebar).lookup("TFrame", "background") or window.winfo_toplevel().cget("background")
        viewport = Canvas(sidebar, width=330, height=360, background=background, highlightthickness=0)
        scrollbar = ttk.Scrollbar(sidebar, orient="vertical", command=viewport.yview)
        scrollbar.pack(side="right", fill="y")
        viewport.pack(side="left", fill="both", expand=True)
        viewport.configure(yscrollcommand=scrollbar.set)
        left = ttk.Frame(viewport)
        content = viewport.create_window(0, 0, window=left, anchor="nw")
        left.bind("<Configure>", lambda _event: viewport.configure(scrollregion=viewport.bbox(content)))
        viewport.bind("<Configure>", lambda event: viewport.itemconfigure(content, width=max(1, event.width)))
    summary_scope = StringVar(window, value="전체")
    if scopes:
        filter_bar = ttk.Frame(left)
        filter_bar.pack(fill="x", pady=(0, 5))
        ttk.Label(filter_bar, text="누계 조회").pack(side="left", padx=(0, 6))
        summary_filter = ttk.Combobox(filter_bar, textvariable=summary_scope, values=("전체", *scopes),
                                      state="readonly", width=10)
        summary_filter.pack(side="left")
    summary_columns = ("method", "unit", "previous", "today", "total")
    summary = ttk.Treeview(left, columns=summary_columns, show="headings", height=12)
    for key, label in zip(summary_columns, ("검사방법", "단위", "전일누계", "금일실적", "총누계")):
        summary.heading(key, text=label)
        summary.column(key, width=66, minwidth=45, anchor="center")
    summary.pack(fill="both", expand=True)
    ttk.Label(left, text="금일 검사량을 단위별로 집계합니다.").pack(anchor="w", pady=(5, 0))
    resource_preview = None
    supervision_preview = None
    preview_resource_group = None
    if profile.profile_id == "sinincheon":
        usage_panel = ttk.LabelFrame(left, text="공정별 투입·사용 내역", padding=6)
        usage_panel.pack(fill="x", pady=(8, 0))
        resource_preview = StringVar(window)
        usage_label = ttk.Label(usage_panel, textvariable=resource_preview, justify="left")
        usage_label.pack(fill="x")
        usage_label.bind("<Configure>", lambda event: usage_label.configure(wraplength=max(1, event.width)))
        ttk.Button(usage_panel, text="투입·사용 내역 입력", command=lambda: edit_resource_usage(
            window, usage_path(), rows, date=date, design=design, selected_group=active_resource_group(),
            worker_names=tuple(worker_names()), worktimes=tuple(worktimes()), equipment_choices=equipment_choices,
            on_saved=on_resource_saved
        )).pack(anchor="w", pady=(5, 0))
        supervision_panel = ttk.LabelFrame(left, text="감독일보 요약", padding=6)
        supervision_panel.pack(fill="x", pady=(8, 0))
        supervision_preview = StringVar(window)
        supervision_label = ttk.Label(supervision_panel, textvariable=supervision_preview, justify="left")
        supervision_label.pack(fill="x")
        supervision_label.bind("<Configure>", lambda event: supervision_label.configure(wraplength=max(1, event.width)))
    variables = {key: StringVar(window) for key, _ in FIELDS}
    review_basis, review_factor, review_evidence, review_message = (StringVar(window) for _ in range(4))
    conversion = {}
    derived_work = {}
    suggested_location = ""
    equipment = StringVar(window)
    equipment_frame = ttk.Frame(toolbar)
    ttk.Label(equipment_frame, text="실제 검사 설비").pack(side="left", padx=(0, 5))
    equipment_box = ttk.Combobox(equipment_frame, textvariable=equipment, state="readonly", width=12)
    equipment_box.pack(side="left")
    additional = BooleanVar(window)
    updating_fields = False
    inline_error = ""
    combos = {}
    choices = {"scope": tuple(scopes), "part": tuple(catalog), "item": (), "method": (), "unit": UNITS,
               "status": STATUSES, "result": RESULT_OPTIONS, "follow_up": FOLLOW_UP_OPTIONS,
               "measured_unit": UNITS, "settled_unit": UNITS}

    for index, (key, label) in enumerate(FIELDS):
        row, col = divmod(index, 3)
        ttk.Label(panel, text=label).grid(row=row, column=col * 2, padx=4, pady=3, sticky="e")
        if key in choices:
            state = "normal" if key in ("result", "follow_up") else "readonly"
            widget = ttk.Combobox(panel, textvariable=variables[key], values=choices[key], state=state, width=19)
            combos[key] = widget
        else:
            widget = ttk.Entry(panel, textvariable=variables[key], width=22)
        widget.grid(row=row, column=col * 2 + 1, padx=4, pady=3, sticky="ew")

    def update_status_suggestions(*_):
        results, follow_ups = STATUS_SUGGESTIONS.get(variables["status"].get(), ((), ()))
        combos["result"]["values"] = tuple(dict.fromkeys((*results, *RESULT_OPTIONS)))
        combos["follow_up"]["values"] = tuple(dict.fromkeys((*follow_ups, *FOLLOW_UP_OPTIONS)))

    variables["status"].trace_add("write", update_status_suggestions)

    def input_context():
        scope = variables["scope"].get()
        official = design_items.get(scope, {}).get(variables["part"].get(), {})
        item = None if additional.get() else official.get(variables["item"].get())
        rule = rules.get(scope, {}).get(item["code"]) if item else None
        return scope, item, rule

    def update_choices(event=None, *, restore=False):
        scope = variables["scope"].get()
        part = variables["part"].get()
        scoped_parts = design_items.get(scope, {})
        if not scopes:
            available_parts = catalog
        elif not scope:
            available_parts = ()
        else:
            available_parts = catalog if additional.get() else scoped_parts
        combos["part"]["values"] = tuple(available_parts)
        if part not in available_parts and not restore:
            variables["part"].set("")
            part = ""
        items = (catalog.get(part, {}) if additional.get() or not scopes else
                 {label: (item["method"],) for label, item in scoped_parts.get(part, {}).items()})
        method = variables["method"].get()
        methods = tuple(dict.fromkeys(value for supported in items.values() for value in supported))
        combos["method"]["values"] = methods
        if method not in methods and not restore:
            method = methods[0] if len(methods) == 1 else ""
            variables["method"].set(method)
        filtered = tuple(label for label, supported in items.items() if method in supported)
        combos["item"]["values"] = filtered
        if variables["item"].get() not in filtered and not restore:
            variables["item"].set("")
        if method == "ECT" and not variables["unit"].get():
            variables["unit"].set("본")
        scope, item, rule = input_context()
        location_equipment_choices = inspection_equipment_choices(item)
        equipment_box["values"] = location_equipment_choices
        if equipment.get() not in location_equipment_choices:
            equipment.set("")
        if location_equipment_choices:
            equipment_frame.pack(side="left", padx=12)
        else:
            equipment_frame.pack_forget()
        signature = (scope, item["code"]) if item else None
        if signature != inline.signature and not restore:
            clear_auto_result()
            clear_derived_work()
            conversion.clear()
            review_basis.set("")
            review_factor.set("")
            review_evidence.set("")
        if rule and "review" in rule:
            reason = REVIEW_REASONS.get(item["code"], rule["review"])
            if item["code"] == "MT-09":
                reason = "HIP TE의 계수 3 적용 여부 확인" if scope == "1CC" else "호기 표기와 적용 범위 확인"
            review_message.set(f"{item['code']} · 환산 기준 확인 필요 · {reason}")
            review_panel.pack(fill="x", before=inline)
        else:
            review_panel.pack_forget()
        inline.configure_rule(signature, rule, conversion.get("inputs"), force=restore, item=item)
        if not restore:
            suggest_location(item)
            recalculate_inline()

    for key in ("scope", "part", "item", "method"):
        combos[key].bind("<<ComboboxSelected>>", update_choices)
    if scopes:
        ttk.Checkbutton(toolbar, text="설계 외 추가검사", variable=additional,
                        command=update_choices).pack(side="left", padx=12)

    conversion_panel = ttk.Frame(panel)
    conversion_panel.grid(row=5, column=0, columnspan=6, sticky="ew", pady=(3, 0))
    review_panel = ttk.LabelFrame(conversion_panel, text="환산 기준")
    ttk.Label(review_panel, textvariable=review_message).pack(anchor="w", padx=5)
    review_controls = ttk.Frame(review_panel)
    review_controls.pack(fill="x", padx=5, pady=3)
    ttk.Combobox(review_controls, textvariable=review_basis, values=REVIEW_BASES,
                 state="readonly", width=22).pack(side="left")
    ttk.Label(review_controls, text="승인 계수 (m/실측 단위)").pack(side="left", padx=5)
    ttk.Entry(review_controls, textvariable=review_factor, width=9).pack(side="left")
    ttk.Label(review_controls, text="승인 근거").pack(side="left", padx=5)
    ttk.Entry(review_controls, textvariable=review_evidence).pack(side="left", fill="x", expand=True)
    inline = InlineConversion(conversion_panel, lambda: recalculate_inline())
    inline.pack(fill="x")

    table_fields = REPORT_FIELDS
    if profile.profile_id == "sinincheon":
        table_fields += (("evidence", "증빙번호"),)
    tree = ttk.Treeview(panel, columns=[key for key, _ in table_fields], show="headings", selectmode="browse", height=11)
    column_widths = {
        "scope": 75, "method": 80, "item": 300, "location": 280, "quantity": 90, "unit": 65,
    }
    for key, label in table_fields:
        tree.heading(key, text=label, anchor="center")
        tree.column(key, width=column_widths.get(key, 125), minwidth=55, anchor="center", stretch=False)
    tree.grid(row=6, column=0, columnspan=6, sticky="nsew", pady=(8, 0))
    scroll = ttk.Scrollbar(panel, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    scroll.grid(row=6, column=6, sticky="ns")
    horizontal = ttk.Scrollbar(panel, orient="horizontal", command=tree.xview)
    tree.configure(xscrollcommand=horizontal.set)
    horizontal.grid(row=7, column=0, columnspan=6, sticky="ew")
    panel.rowconfigure(6, weight=1)
    for col in (1, 3, 5):
        panel.columnconfigure(col, weight=1)
    status = StringVar(window)
    ttk.Label(panel, textvariable=status).grid(row=9, column=0, columnspan=6, sticky="w")
    save_status = None
    if profile.profile_id == "sinincheon":
        save_status = StringVar(window)
        ttk.Label(panel, textvariable=save_status).grid(row=10, column=0, columnspan=6, sticky="w")

    def refresh():
        for item in tree.get_children():
            tree.delete(item)
        for index, row in enumerate(rows):
            tree.insert("", "end", iid=str(index), values=[
                inspection_scope(row) or "미지정" if key == "scope"
                else row.get("evidence") or "미기록" if key == "evidence" else row.get(key, "")
                for key, _ in table_fields
            ])
        status.set(f"{date} · 저장된 검사 {len(rows)}건" if save_status is None else "")
        refresh_summary()
        refresh_resource_preview()
        refresh_supervision_preview()
        refresh_save_status()

    def refresh_summary(_event=None):
        for item in summary.get_children():
            summary.delete(item)
        try:
            scope = summary_scope.get()
            totals = summarize_rows(data_dir, date, rows, None if scope == "전체" else scope)
        except (OSError, ValueError, InvalidOperation, KeyError) as error:
            status.set(f"{date} · 누계 조회 오류: {error}")
            return
        for (method, unit), (previous, today) in sorted(totals.items()):
            summary.insert("", "end", values=(method, unit, format(previous, "f"), format(today, "f"),
                                              format(previous + today, "f")))

    if scopes:
        summary_filter.bind("<<ComboboxSelected>>", refresh_summary)

    def reset():
        selection = tree.selection()
        if selection:
            tree.selection_remove(*selection)
        nonlocal updating_fields, inline_error, suggested_location
        updating_fields = True
        for var in variables.values():
            var.set("")
        updating_fields = False
        inline_error = ""
        suggested_location = ""
        equipment.set("")
        additional.set(False)
        conversion.clear()
        derived_work.clear()
        update_choices()

    def load_selection(_event):
        nonlocal updating_fields, inline_error, suggested_location
        refresh_resource_preview()
        if tree.selection():
            row = rows[int(tree.selection()[0])]
            updating_fields = True
            for key, var in variables.items():
                var.set(inspection_scope(row) if key == "scope" else row.get(key, ""))
            conversion.clear()
            derived_work.clear()
            conversion.update(row.get("design_ref", {}))
            conversion.update(row.get("conversion", {}))
            review_basis.set(conversion.get("basis", ""))
            review_factor.set(conversion.get("factor", ""))
            review_evidence.set(conversion.get("approval", ""))
            updating_fields = False
            scope = inspection_scope(row)
            labels = design_items.get(scope, {}).get(row.get("part"), {})
            additional.set(bool(scopes and row.get("item") not in labels))
            inline_error = ""
            suggested_location = ""
            equipment.set(row.get("equipment", ""))
            update_choices(restore=True)

    def suggest_location(item, rule=None, inputs=None):
        nonlocal suggested_location
        current = variables["location"].get()
        if current and current != suggested_location:
            return
        suggested_location = inspection_location(item, rule, inputs, equipment.get()) if item else ""
        variables["location"].set(suggested_location)

    def select_equipment(_event=None):
        nonlocal suggested_location
        _, item, rule = input_context()
        inputs = conversion.get("inputs") if rule else None
        # An explicit equipment selection requests a new location suggestion.
        suggested_location = variables["location"].get()
        suggest_location(item, rule, inputs)

    equipment_box.bind("<<ComboboxSelected>>", select_equipment)

    def clear_auto_result():
        if variables["correction"].get().startswith(("설계서 자동환산", "승인 기준 자동환산")):
            for key in ("settled", "settled_unit", "correction"):
                variables[key].set("")

    def clear_derived_work():
        nonlocal updating_fields
        if derived_work and all(variables[key].get() == value for key, value in derived_work.items()):
            updating_fields = True
            try:
                for key in derived_work:
                    variables[key].set("")
            finally:
                updating_fields = False
        derived_work.clear()

    def store_conversion(scope, item, rule, inputs, value):
        label = f"{item['code']} · {item['name']}"
        source = f"{scope} {rule['sheet'].strip()}!{rule['output']}"
        evidence = ", ".join(f"{rule['fields'][cell]} {amount}" for cell, amount in inputs.items())
        note = f"설계서 자동환산 · {source} · {evidence}"
        variables["settled"].set(value)
        variables["settled_unit"].set(rule["unit"])
        variables["correction"].set(note)
        conversion.clear()
        conversion.update(scope=scope, code=item["code"], item=label, method=item["method"],
                          inputs=inputs, source=source, qty=value, unit=rule["unit"], note=note)

    def recalculate_inline(*_):
        nonlocal updating_fields, inline_error
        if updating_fields:
            return
        inline_error = ""
        scope, item, rule = input_context()
        if rule and "review" in rule:
            if not review_basis.get():
                return
            clear_auto_result()
            conversion.clear()
            measured = variables["measured"].get().strip()
            unit = variables["measured_unit"].get()
            factor = review_factor.get().strip() if review_basis.get() == REVIEW_BASES[1] else ""
            approval = review_evidence.get().strip()
            try:
                if not approval:
                    raise ValueError("적용 기준을 확인한 승인 문서나 근거를 입력해 주세요.")
                value = reviewed_length(review_basis.get(), measured, unit, factor)
            except (ValueError, DecimalException) as error:
                inline_error = str(error) if isinstance(error, ValueError) else "실측량과 승인 계수를 숫자로 입력해 주세요."
                return
            source = f"{scope} {rule['sheet'].strip()}!{rule['output']}"
            details = f"{measured} {unit}" + (f" × {factor}" if factor else "")
            note = f"승인 기준 자동환산 · {review_basis.get()} · {details} · {approval}"
            variables["settled"].set(value)
            variables["settled_unit"].set("m")
            variables["correction"].set(note)
            conversion.update(scope=scope, code=item["code"], item=variables["item"].get(),
                              method=item["method"], basis=review_basis.get(), factor=factor,
                              approval=approval, measured=measured, measured_unit=unit,
                              source=source, qty=value, unit="m", note=note)
            return
        if not rule:
            return
        inline.update_group_previews()
        previous_inputs = conversion.get("inputs")
        if not previous_inputs and not inline.fields and len(rule["fields"]) > 1:
            return
        entered = inline.entered(variables["quantity"].get().strip())
        if not entered:
            clear_auto_result()
            clear_derived_work()
            conversion.clear()
            suggest_location(item)
            inline.message.set("금일 검사량을 입력하세요." if len(rule["fields"]) == 1 else "오늘 검사한 세부 구분만 입력하세요.")
            return
        try:
            value = conversion_inputs(rule, entered)
        except (ValueError, DecimalException, SyntaxError) as error:
            clear_auto_result()
            clear_derived_work()
            conversion.clear()
            inline_error = str(error) if isinstance(error, ValueError) else "환산 수량을 확인해 주세요."
            inline.message.set(inline_error)
            return
        store_conversion(scope, item, rule, entered, value)
        suggest_location(item, rule, entered)
        updating_fields = True
        try:
            if len(rule["fields"]) == 1 and not variables["unit"].get():
                variables["unit"].set("본" if rule["unit"] == "본" else "개")
            elif rule["unit"] == "본":
                variables["quantity"].set(value)
                variables["unit"].set("본")
                derived_work.update(quantity=value, unit="본")
            else:
                primary = [(rule["fields"][address].rsplit(" / ", 1)[-1], Decimal(amount))
                           for address, amount in entered.items()]
                counts = [(label, qty) for label, qty in primary if "검사개소" in label or "Pin수량" in label]
                bucket_counts = [qty for label, qty in primary if label == "Bucket 수(개)"]
                if bucket_counts and all(label in {"Bucket 수(개)", "검사횟수"} for label, _ in primary):
                    variables["quantity"].set(format(sum(bucket_counts), "f"))
                    variables["unit"].set("개")
                    derived_work.update(quantity=variables["quantity"].get(), unit="개")
                elif item["code"] == "UT-05" and primary and all(label == "수량" for label, _ in primary):
                    variables["quantity"].set(format(sum(qty for _, qty in primary), "f"))
                    variables["unit"].set("개")
                    derived_work.update(quantity=variables["quantity"].get(), unit="개")
                elif counts and all(any(word in label for word in ("검사개소", "Pin수량", "검사면", "검사횟수"))
                                  for label, _ in primary):
                    unit = "개소" if "검사개소" in counts[0][0] else "개"
                    if all(("개소" if "검사개소" in label else "개") == unit for label, _ in counts):
                        variables["quantity"].set(format(sum(qty for _, qty in counts), "f"))
                        variables["unit"].set(unit)
                        derived_work.update(quantity=variables["quantity"].get(), unit=unit)
        finally:
            updating_fields = False
        inline.message.set(f"자동환산 {value} {rule['unit']} · {rule['sheet'].strip()}!{rule['output']}")

    def apply_conversion(scope, item, rule, inputs, value):
        nonlocal inline_error
        additional.set(False)
        variables["scope"].set(scope)
        variables["part"].set(DESIGN_PARTS.get(item["part"], item["part"]))
        variables["item"].set(f"{item['code']} · {item['name']}")
        variables["method"].set(item["method"])
        inline_error = ""
        if rule is None:
            clear_auto_result()
            conversion.clear()
            suggest_location(item)
        else:
            store_conversion(scope, item, rule, inputs, value)
            suggest_location(item, rule, inputs)
        update_choices(restore=True)

    variables["quantity"].trace_add("write", recalculate_inline)
    for variable in (review_basis, review_factor, review_evidence, variables["measured"], variables["measured_unit"]):
        variable.trace_add("write", lambda *_: recalculate_inline() if review_basis.get() else None)

    def commit(next_rows):
        try:
            if profile.profile_id == "sinincheon":
                from .services.power_record_guard import save_inspections
                save_inspections(profile, path, rows, next_rows)
            elif read_inspections(path, profile.profile_id) != rows:
                raise ValueError("다른 창에서 일보가 변경됐습니다. 창을 닫고 다시 열어 주세요.")
            else:
                save_rows(path, next_rows)
        except (OSError, ValueError, KeyError, TypeError, AttributeError) as error:
            messagebox.showerror("저장 오류", str(error), parent=window)
            return False
        rows[:] = next_rows
        refresh()
        reset()
        return True

    def save():
        row = {key: var.get().strip() for key, var in variables.items()}
        matches_conversion = bool(conversion) and all(row[key] == conversion.get(field) for key, field in (
            ("scope", "scope"), ("item", "item"), ("method", "method"),
            ("settled", "qty"), ("settled_unit", "unit"), ("correction", "note"),
        ))
        try:
            if inline_error and row["status"] not in ("미시행", "제외"):
                raise ValueError(inline_error)
            if scopes and row["scope"] not in scopes:
                raise ValueError("CC(호기)를 먼저 선택해 주세요.")
            if (row["correction"].startswith(("설계서 자동환산", "승인 기준 자동환산")) or conversion.get("basis")) and not matches_conversion:
                raise ValueError("호기·검사항목 또는 환산물량이 변경되었습니다. 다시 자동환산하거나 직접 입력 근거를 적어 주세요.")
            if not all(row[key] for key in ("part", "item", "method", "location", "status")):
                raise ValueError("설비, 항목, 검사방법, 위치, 진행 상태를 입력해 주세요.")
            if row["status"] not in ("미시행", "제외") and not row["quantity"]:
                raise ValueError("금일 검사량을 입력해 주세요.")
            for key, unit in (("quantity", "unit"), ("measured", "measured_unit"), ("settled", "settled_unit")):
                if row[key]:
                    value = Decimal(row[key])
                    if not value.is_finite() or value < 0 or not row[unit]:
                        raise ValueError("수량은 0 이상의 숫자로 입력하고 단위를 선택해 주세요.")
                    if key == "quantity" and row["status"] in ("미시행", "제외") and value:
                        raise ValueError("미시행·제외 항목의 검사량은 비우거나 0을 입력해 주세요.")
        except (ValueError, InvalidOperation) as error:
            messagebox.showwarning("입력 확인", str(error) if isinstance(error, ValueError) else "수량은 숫자로 입력해 주세요.", parent=window)
            return
        next_rows = rows.copy()
        official = None if additional.get() else design_items.get(row["scope"], {}).get(row["part"], {}).get(row["item"])
        if official and row["method"] == official["method"]:
            row["design_ref"] = {**{key: row[key] for key in ("scope", "item", "method")}, "code": official["code"]}
        if matches_conversion:
            row["conversion"] = conversion.copy()
        if equipment.get():
            row["equipment"] = equipment.get()
        if tree.selection():
            index = int(tree.selection()[0])
            row["id"] = rows[index]["id"]
            for key in ("photos", "evidence"):
                if key in rows[index]:
                    row[key] = rows[index][key]
            next_rows[index] = row
        else:
            row["id"] = uuid4().hex
            next_rows.append(row)
        commit(next_rows)

    def edit_photos():
        selection = tree.selection()
        if not selection:
            messagebox.showinfo("사진 첨부", "저장된 검사 행을 먼저 선택해 주세요.", parent=window)
            return
        index = int(selection[0])
        original = rows[index]
        photos = list(original.get("photos", []))
        pending = {}
        dialog = Toplevel(window)
        dialog.title("검사 사진 첨부")
        dialog.transient(window)
        dialog.grab_set()
        ttk.Label(dialog, text=f"{original['method']} · {original['item']} · {original['location']}").pack(padx=12, pady=8)
        photo_list = ttk.Treeview(dialog, columns=("name", "cover"), show="headings", selectmode="browse", height=8)
        photo_list.heading("name", text="파일명")
        photo_list.heading("cover", text="표지 사진")
        photo_list.pack(fill="both", expand=True, padx=12)

        def show_photos():
            photo_list.delete(*photo_list.get_children())
            for i, photo in enumerate(photos):
                photo_list.insert("", "end", iid=str(i), values=(photo["name"], "지정" if photo["cover"] else ""))

        def add_photos():
            for filename in filedialog.askopenfilenames(parent=dialog, filetypes=[("사진", "*.jpg *.jpeg *.png")]):
                source = Path(filename)
                key = uuid4().hex + source.suffix.lower()
                pending[key] = source
                photos.append({"file": key, "name": source.name, "cover": not photos})
            show_photos()

        def set_cover():
            chosen = photo_list.selection()
            if chosen:
                for i, photo in enumerate(photos):
                    photos[i] = {**photo, "cover": i == int(chosen[0])}
                show_photos()

        def detach():
            chosen = photo_list.selection()
            if chosen:
                photos.pop(int(chosen[0]))
                if photos and not any(photo["cover"] for photo in photos):
                    photos[0] = {**photos[0], "cover": True}
                show_photos()

        def save_photos():
            copied = []
            committed = False
            try:
                folder = data_dir / "inspection_photos"
                for photo in photos:
                    key = photo["file"]
                    if key in pending:
                        from PIL import Image

                        with Image.open(pending[key]) as image:
                            if image.format not in ("JPEG", "PNG"):
                                raise ValueError("JPEG 또는 PNG 사진만 첨부할 수 있습니다.")
                            image.verify()
                        folder.mkdir(exist_ok=True)
                        target = folder / key
                        copied.append(target)
                        copyfile(pending[key], target)
                next_rows = rows.copy()
                next_rows[index] = {**original, "photos": photos}
                committed = commit(next_rows)
                if committed:
                    dialog.destroy()
            except (ImportError, OSError, ValueError) as error:
                messagebox.showerror("사진 저장 오류", str(error), parent=dialog)
            finally:
                if not committed:
                    for target in copied:
                        target.unlink(missing_ok=True)

        actions = ttk.Frame(dialog)
        actions.pack(padx=12, pady=8)
        for label, action in (("사진 추가", add_photos), ("표지로 지정", set_cover),
                              ("첨부 해제", detach), ("저장", save_photos), ("취소", dialog.destroy)):
            ttk.Button(actions, text=label, command=action).pack(side="left", padx=3)
        show_photos()

    def remove():
        if tree.selection() and messagebox.askyesno("검사일보", "선택한 검사 행을 삭제할까요?", parent=window):
            next_rows = rows.copy()
            del next_rows[int(tree.selection()[0])]
            commit(next_rows)

    def usage_path():
        return data_dir / f"power_resource_usage_{date}.json"

    def supervision_path():
        return data_dir / f"power_supervision_{date}.json"

    def load_supervision():
        return next(iter(read_rows(supervision_path())), {})

    def refresh_save_status():
        if save_status is None:
            return
        report_day = calendar_date.fromisoformat(date)
        if saved_calendar is not None:
            if saved_report_dates(data_dir, date):
                if report_day not in saved_date_events:
                    saved_date_events[report_day] = saved_calendar.calevent_create(report_day, "저장된 일보", "saved_report")
            elif report_day in saved_date_events:
                saved_calendar.calevent_remove(saved_date_events.pop(report_day))
        try:
            processes = len({(entry["scope"], entry["method"]) for entry in read_rows(usage_path())})
            resources = f"투입 내역 {processes}공정 저장"
        except (OSError, ValueError, KeyError):
            resources = "투입 내역 조회 오류"
        try:
            saved = load_supervision()
            recorded = any(saved.get(key) for key, _ in SUPERVISOR_FIELDS)
            supervision = "감독일보 보완 저장" if recorded else "감독일보 보완 미기록"
        except (OSError, ValueError):
            supervision = "감독일보 보완 조회 오류"
        save_status.set(f"{date} · 검사 {len(rows)}건 저장 · {resources} · {supervision}")

    def on_resource_saved(group):
        refresh_resource_preview(group)
        refresh_save_status()

    def supervision_for_edit():
        saved = load_supervision()
        if saved:
            return saved
        earlier = sorted(p for p in data_dir.glob("power_supervision_????-??-??.json")
                         if p.name < supervision_path().name)
        previous = next(iter(read_rows(earlier[-1])), {}) if earlier else {}
        if previous.get("carry") and previous.get("issues"):
            return {"issues": previous["issues"], "carry": True, "carried_in": True}
        return {}

    def refresh_supervision_preview():
        if supervision_preview is None:
            return
        try:
            saved = supervision_for_edit()
        except (OSError, ValueError):
            supervision_preview.set("감독일보를 불러오지 못했습니다.")
            return

        def excerpt(value):
            line = " ".join(value.split())
            return line if len(line) <= 42 else line[:41] + "…"

        issues = excerpt(saved.get("issues", "")) or "미기록"
        if saved.get("carried_in"):
            issues = f"[이월 · 미저장] {issues}"
        plan = excerpt(saved.get("plan", "")) or "미기록"
        supervision_preview.set(f"특이사항·미결  {issues}\n명일 계획  {plan}")

    def edit_supervision():
        try:
            saved = supervision_for_edit()
        except (OSError, ValueError) as error:
            messagebox.showerror("감독일보 조회 오류", str(error), parent=window)
            return
        dialog = Toplevel(window)
        dialog.title(f"{date} 감독일보")
        dialog.transient(window)
        dialog.grab_set()
        panel = ttk.Frame(dialog, padding=12)
        panel.pack(fill="both", expand=True)
        inputs = {}
        for key, label in SUPERVISOR_FIELDS:
            ttk.Label(panel, text=label).pack(anchor="w")
            field = Text(panel, width=64, height=3, wrap="word")
            field.insert("1.0", saved.get(key, ""))
            field.pack(fill="x", pady=(0, 6))
            inputs[key] = field
        carry = BooleanVar(dialog, value=saved.get("carry", False))
        ttk.Checkbutton(panel, text="미결 조치를 다음 작성일에 이월", variable=carry).pack(anchor="w")

        def save_supervision():
            values = {key: field.get("1.0", "end-1c").strip() for key, field in inputs.items()}
            try:
                save_rows(supervision_path(), [{**load_supervision(), **values, "carry": carry.get()}])
            except (OSError, ValueError) as error:
                messagebox.showerror("감독일보 저장 오류", str(error), parent=dialog)
                return
            status.set("감독일보 보완 내용 저장 완료")
            refresh_supervision_preview()
            refresh_save_status()
            dialog.destroy()

        ttk.Button(panel, text="저장", command=save_supervision).pack(anchor="e")

    def edit_evidence():
        selected = tree.selection()
        if not selected:
            messagebox.showinfo("증빙번호", "검사 행을 먼저 선택해 주세요.", parent=window)
            return
        index = int(selected[0])
        dialog = Toplevel(window)
        dialog.title("검사 행 증빙번호")
        dialog.transient(window)
        dialog.grab_set()
        ttk.Label(dialog, text="검사기록지·성적서·사진대장 번호").pack(padx=12, pady=6)
        evidence = StringVar(dialog, value=rows[index].get("evidence", ""))
        field = ttk.Entry(dialog, textvariable=evidence, width=55)
        field.pack(padx=12)
        field.focus_set()

        def save_evidence():
            next_rows = rows.copy()
            next_rows[index] = {**rows[index], "evidence": evidence.get().strip()}
            if commit(next_rows):
                dialog.destroy()

        ttk.Button(dialog, text="저장", command=save_evidence).pack(pady=8)

    def active_resource_group():
        selection = tree.selection()
        if selection:
            row = rows[int(selection[0])]
            return inspection_scope(row), row.get("method", "")
        if preview_resource_group is not None:
            return preview_resource_group
        if not rows:
            return None
        row = rows[0]
        return inspection_scope(row), row.get("method", "")

    def refresh_resource_preview(saved_group=None):
        nonlocal preview_resource_group
        if resource_preview is None:
            return
        if saved_group is not None:
            preview_resource_group = saved_group
        group = saved_group or active_resource_group()
        if group is None:
            resource_preview.set("투입·사용 내역 입력에서 설계 공정을 선택할 수 있습니다.")
            return
        try:
            usage = read_rows(usage_path())
        except (OSError, ValueError) as error:
            resource_preview.set(f"사용 내역 조회 오류: {error}")
            return
        entry = next((row for row in usage if (row["scope"], row["method"]) == group), {})
        lines = [" / ".join(group)]
        for key, label in zip(RESOURCE_FIELDS, ("투입인원", "약품 사용", "장비 사용")):
            lines.append(f"{label}  {resource_value(entry, key) or '미기록'}")
        resource_preview.set("\n".join(lines))

    def export():
        if not rows and profile.profile_id != "sinincheon":
            messagebox.showinfo("검사일보", "저장된 검사 내역이 없습니다.", parent=window)
            return
        target = filedialog.asksaveasfilename(
            parent=window, initialfile=f"{date}_{profile.display_name}_검사일보.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
        )
        if target:
            try:
                resources = read_rows(usage_path()) if profile.profile_id == "sinincheon" else None
                export_rows(target, profile.display_name, date, rows, design=design, data_dir=data_dir,
                            resource_usage=resources, supervision=load_supervision() if resources is not None else None)
            except (ImportError, OSError, ValueError) as error:
                messagebox.showerror("엑셀 출력 오류", str(error), parent=window)
            else:
                status.set(f"{len(rows)}건 엑셀 출력 완료")

    tree.bind("<<TreeviewSelect>>", load_selection)

    def change_date(_event=None):
        nonlocal date, path, preview_resource_group
        next_date = date_entry.get_date().isoformat()
        if next_date == date:
            return
        selection = tree.selection()
        original = rows[int(selection[0])] if selection else {}
        if (equipment.get() != original.get("equipment", "") or
                any(var.get() != (inspection_scope(original) if key == "scope" else original.get(key, ""))
                    for key, var in variables.items())):
            if not messagebox.askyesno("검사일자 변경", "저장하지 않은 입력을 버리고 날짜를 바꿀까요?", parent=window):
                date_entry.set_date(calendar_date.fromisoformat(date))
                return
        next_path = data_dir / f"power_inspection_{next_date}.json"
        try:
            next_rows = read_inspections(next_path, profile.profile_id)
        except (OSError, ValueError) as error:
            date_entry.set_date(calendar_date.fromisoformat(date))
            messagebox.showerror("검사일보 조회 오류", str(error), parent=window)
            return
        date, path = next_date, next_path
        preview_resource_group = None
        rows[:] = next_rows
        refresh()
        reset()

    date_entry.bind("<<DateEntrySelected>>", change_date)
    commands = ttk.Frame(panel)
    commands.grid(row=8, column=0, columnspan=6, sticky="w", pady=8)
    buttons = [("새 행", reset), ("검사 행 저장" if save_status is not None else "행 저장", save)]
    if profile.profile_id == "sinincheon":
        buttons.extend((("사진 첨부", edit_photos), ("증빙번호", edit_evidence), ("감독일보 보완", edit_supervision)))
    buttons.extend((("선택 행 삭제", remove), ("엑셀 출력", export)))
    for label, action in buttons:
        ttk.Button(commands, text=label, command=action).pack(side="left", padx=(0, 6))
    if design is not None:
        ttk.Button(commands, text="설계서 자동환산",
                   command=lambda: open_conversion_editor(
                       window, design, rules, {**conversion, "scope": variables["scope"].get()}, apply_conversion
                   )).pack(side="left")
    update_choices()
    refresh()
