"""Shinincheon inspection results from the selected unit's saved diaries."""
import json
from datetime import date
from decimal import Decimal
from pathlib import Path
from tkinter import StringVar, filedialog, messagebox, ttk

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from site_apps.central.src.power_billing_view import compare_daily_inspections, design_path, load_dated_rows
from site_apps.central.src.power_inspection_log import inspection_scope
from site_apps.central.src.reports.ut_report_view import _make_table
from site_apps.central.src.services.power_closure_report import METHODS, NEW_SCOPES, enabled
from site_apps.central.src.site_profile import get_power_report_data_dir


SUMMARY = ("설비 파트", "검사방법", "항목코드", "검사항목", "단위", "설계량", "일보 환산누계", "설계량 − 누계")
DETAIL = ("검사일", "호기", "설비 파트", "검사방법", "항목코드", "검사항목", "설비 위치", "실제 검사량",
          "실제 단위", "진행 상태", "판정", "후속조치", "정산물량", "정산 단위", "세부 환산 입력", "환산 근거")


def summary_precision(unit):
    return 0 if unit == "본" else 3


def collect_results(profile, scope, cutoff):
    if not enabled(profile) or scope not in NEW_SCOPES:
        raise ValueError("비파괴검사 결과서는 신인천 1·3·4CC에서 발행할 수 있습니다.")
    source = design_path(profile)
    design = json.loads(source.read_text(encoding="utf-8"))
    rules = json.loads(source.with_name("inspection_conversion.json").read_text(encoding="utf-8")).get(scope, {})
    dated = load_dated_rows(get_power_report_data_dir(profile), profile.profile_id, cutoff)
    scoped, unknown = [], []
    for day, row in dated:
        row_scope = inspection_scope(row)
        if row_scope == scope:
            scoped.append((day, row))
        elif not row_scope and row.get("status") not in ("미시행", "제외"):
            unknown.append(dict(row, day=day, reason="호기 미지정"))
    totals, linked, pending = compare_daily_inspections(
        design, [(day, row) for day, row in scoped if row.get("status") == "검사완료"],
    )
    pending.extend(dict(row, day=day, reason="검사완료 전") for day, row in scoped
                   if row.get("status") not in ("검사완료", "미시행", "제외"))
    quantities = {}
    for row in linked:
        quantities[row["code"]] = quantities.get(row["code"], Decimal(0)) + Decimal(str(row["settled"]))
    section = design["sections"][scope]
    summary = []
    for method in METHODS:
        qty = totals.get((scope, method), Decimal(0))
        planned = Decimal(str(section["qty"][method]))
        summary.append(("검사방법별 합계", "UT(PAUT 포함)" if method == "UT" else method, "", "",
                        "본" if method == "ECT" else "m", float(planned), float(qty), float(planned - qty)))
    for item in section["items"]:
        qty = quantities.get(item["code"], Decimal(0))
        planned = Decimal(str(item["qty"]))
        summary.append((item["part"], item["method"], item["code"], item["name"],
                        "본" if item["group"] == "ECT" else "m", float(planned), float(qty), float(planned - qty)))

    def detail(row):
        conversion = row.get("conversion") or {}
        code = row.get("code") or (row.get("design_ref") or conversion).get("code", "")
        fields = rules.get(code, {}).get("fields", {})
        inputs = " / ".join(f"{fields.get(cell, cell)} {value}" for cell, value in (conversion.get("inputs") or {}).items())
        if conversion.get("basis"):
            inputs = " / ".join(str(value) for value in (
                conversion["basis"], conversion.get("measured"), conversion.get("measured_unit"),
                conversion.get("factor"), conversion.get("approval"),
            ) if value)
        return (row.get("day", ""), inspection_scope(row), row.get("part", ""), row.get("method", ""), code,
                row.get("item", ""), row.get("location", ""), row.get("quantity", ""), row.get("unit", ""),
                row.get("status", ""), row.get("result", ""), row.get("follow_up", ""),
                row.get("settled", ""), row.get("settled_unit", ""), inputs, row.get("correction", ""))

    return {
        "summary": summary, "results": [detail(dict(row, day=day)) for day, row in scoped],
        "methods": {method: [detail(row) for row in linked if row["group"] == method] for method in METHODS},
        "pending": [(*detail(row), row["reason"]) for row in (*pending, *unknown)],
    }


def write_results(target, project, scope, cutoff, report):
    workbook = Workbook()
    workbook.remove(workbook.active)
    sheets = [("검사결과", DETAIL, report["results"]), ("검사물량 요약", SUMMARY, report["summary"])]
    sheets.extend((f"{method} 실검사", DETAIL, report["methods"][method]) for method in METHODS)
    sheets.append(("확인 필요", (*DETAIL, "확인 사유"), report["pending"]))
    try:
        for name, headings, rows in sheets:
            sheet = workbook.create_sheet(name)
            sheet.append([f"{project} · {scope} · {cutoff.isoformat()} 기준"])
            sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headings))
            sheet["A1"].font = Font(bold=True, size=13)
            sheet.append(headings)
            for cell in sheet[2]:
                cell.fill = PatternFill("solid", fgColor="24476A")
                cell.font = Font(color="FFFFFF", bold=True)
            for row in rows:
                sheet.append(row)
                if headings == SUMMARY:
                    number_format = "#,##0" if summary_precision(row[4]) == 0 else "#,##0.000"
                    for column in (6, 7, 8):
                        sheet.cell(sheet.max_row, column).number_format = number_format
                for cell in sheet[sheet.max_row]:
                    if cell.data_type == "f":
                        cell.data_type = "s"
            for index, heading in enumerate(headings, 1):
                sheet.column_dimensions[get_column_letter(index)].width = (
                    48 if heading in ("검사항목", "설비 위치", "세부 환산 입력", "환산 근거") else 17
                )
            sheet.freeze_panes = "A3"
            sheet.auto_filter.ref = f"A2:{get_column_letter(len(headings))}{sheet.max_row}"
            sheet.print_title_rows = "1:2"
            sheet.page_setup.orientation = "landscape"
            sheet.page_setup.fitToWidth = 1
            sheet.page_setup.fitToHeight = 0
            sheet.sheet_properties.pageSetUpPr.fitToPage = True
        workbook.save(target)
    finally:
        workbook.close()


def build_results_tab(parent, profile):
    frame = ttk.Frame(parent, padding=10)
    frame.pack(fill="both", expand=True)
    bar = ttk.Frame(frame)
    bar.pack(fill="x")
    scope = StringVar(parent, value=NEW_SCOPES[0])
    cutoff = StringVar(parent, value=date.today().isoformat())
    status = StringVar(parent)
    ttk.Label(bar, text="호기").pack(side="left")
    scope_box = ttk.Combobox(bar, values=NEW_SCOPES, textvariable=scope, state="readonly", width=8)
    scope_box.pack(side="left", padx=5)
    ttk.Label(bar, text="기준일").pack(side="left")
    ttk.Entry(bar, textvariable=cutoff, width=12).pack(side="left", padx=5)
    ttk.Label(frame, textvariable=status).pack(anchor="w", pady=4)
    tabs = ttk.Notebook(frame)
    tabs.pack(fill="both", expand=True)
    tables = {}
    for key, title, headings in (
        ("summary", "검사물량 요약", SUMMARY), ("results", "검사결과", DETAIL),
        ("pending", "확인 필요", (*DETAIL, "확인 사유")),
    ):
        page = ttk.Frame(tabs)
        tabs.add(page, text=title)
        labels = {f"col{i}": heading for i, heading in enumerate(headings)}
        tables[key] = _make_table(page, labels,
                                  widths={col: 260 for col, heading in labels.items()
                                          if heading in ("검사항목", "설비 위치", "환산 근거")})

    def refresh(_event=None):
        for table in tables.values():
            table.delete(*table.get_children())
        status.set("")
        try:
            day = date.fromisoformat(cutoff.get().strip())
            selected = scope.get()
            report = collect_results(profile, selected, day)
        except (OSError, ValueError, KeyError) as error:
            messagebox.showwarning("비파괴검사 결과서", str(error), parent=parent)
            return None
        for key, table in tables.items():
            for row in report[key]:
                if key == "summary":
                    precision = summary_precision(row[4])
                    row = (*row[:5], *(f"{value:,.{precision}f}" for value in row[5:]))
                table.insert("", "end", values=row)
        status.set(f"{selected} · {day}까지 일보 {len(report['results'])}건 · 확인 필요 {len(report['pending'])}건")
        return selected, day, report

    def export():
        result = refresh()
        if result is None:
            return
        selected, day, report = result
        if not report["results"]:
            messagebox.showinfo("비파괴검사 결과서", "선택한 호기에 발행할 일보가 없습니다.", parent=parent)
            return
        target = filedialog.asksaveasfilename(parent=parent, defaultextension=".xlsx",
                                              initialfile=f"비파괴검사 결과서_{selected}_{day}.xlsx",
                                              filetypes=[("Excel", "*.xlsx")])
        if target:
            try:
                write_results(target, profile.display_name, selected, day, report)
            except (OSError, ValueError) as error:
                messagebox.showerror("비파괴검사 결과서", str(error), parent=parent)
            else:
                status.set(f"{selected} 결과서 저장 · {target}")

    ttk.Button(bar, text="일보 누계 불러오기", command=refresh).pack(side="left", padx=4)
    ttk.Button(bar, text="결과서 엑셀 발행", command=export).pack(side="left")
    scope_box.bind("<<ComboboxSelected>>", refresh)
    refresh()
