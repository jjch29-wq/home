"""Read UT draft data from historical workbooks and export it to a code-specific form."""
from pathlib import Path
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from site_apps.central.src.services.report_catalog_service import _clean_text, _customer_from_report_rows, _iter_workbook_rows


_COVER_FIELDS = (
    ("발주처", 4, 12), ("보고서 번호", 6, 12), ("공사명", 9, 1), ("품명", 9, 5),
    ("계약번호", 9, 10), ("도면/제작번호", 11, 1), ("표면상태", 11, 5),
    ("적용규격 / 절차서 / 개정", 11, 10), ("재질", 13, 1), ("두께", 13, 2),
    ("용접방법", 13, 5), ("시험장비", 15, 2), ("장비 일련번호", 15, 6),
)
_BEFORE_LOCATION = ("확인번호", "합", "불")
_FROM_LOCATION = ("위치 X / 소견", "위치 Y", "길이", "폭", "깊이", "DAC 최대", "비고")
UT_DETAIL_FIELDS = ("분류", *_FROM_LOCATION[:-1])
UT_COVER_FIELDS = (*(label for label, _, _ in _COVER_FIELDS), "검사일자")
_PART_DIMENSION = re.compile(
    r"(?:[ØΦφ⌀]\s*\d+(?:\.\d+)?(?:\s*[xX×*]\s*\d+(?:\.\d+)?)*(?:\s*(?:mm|L))?"
    r"|\d+(?:\.\d+)?(?:\s*[xX×*]\s*\d+(?:\.\d+)?)+(?:\s*(?:mm|L))?)"
    r"(?![\w.])",
    re.I,
)
_PART_QUANTITY = re.compile(r"(?<![\w.])(\d+)\s*EA\b", re.I)


def _compact(value):
    return re.sub(r"[\s.]", "", _clean_text(value)).casefold()


def ut_result_grid_rows(report, *, company=""):
    """Map each original UT result to its own result-grid row."""
    cover = report["cover"]
    grid_rows = []
    for result in report["rows"]:
        remark = _clean_text(result.get("비고")).translate(str.maketrans("Ｘｘ＊", "Xx*"))
        sizes = dict.fromkeys(
            re.sub(r"\s+", "", match.group()).translate(str.maketrans("xX*Φφ⌀", "×××ØØØ"))
            for match in _PART_DIMENSION.finditer(remark)
        )
        quantity = _PART_QUANTITY.search(remark)
        grid_rows.append({
            "업체": company,
            "검사방법": "UT",
            "품명": _clean_text(cover.get("품명")),
            "라인번호": _clean_text(cover.get("도면/제작번호")),
            "Joint No.": result["확인번호"],
            "재질": _clean_text(cover.get("재질")),
            "관경": " / ".join(sizes),
            "두께": _clean_text(cover.get("두께")),
            "규격": _clean_text(cover.get("적용규격 / 절차서 / 개정")),
            "수량": quantity.group(1) if quantity else "",
        })
    return grid_rows


def prepare_ut_history_report(rows, catalog, fields, *, selected_item=None):
    """Build an unsigned UT report from the selected saved inspection rows."""
    from site_apps.central.src.reports.ndt_history_import import smb_history_preview_row
    from site_apps.central.src.services.smb_template_filler import smb_report_context

    if not rows:
        raise ValueError("출력할 UT 검사 행을 선택해 주세요.")
    context = smb_report_context(
        [smb_history_preview_row(row) for row in rows], "UT", catalog, selected_item=selected_item,
    )
    if not context["standard"]:
        raise ValueError("일보에 저장된 UT 적용규격에서 양식 코드를 확인할 수 없습니다.")
    inspections = []
    for index, row in enumerate(rows, 1):
        identifier = _clean_text(row.get("Joint No."))
        if not identifier:
            raise ValueError(f"선택한 {index}번째 행의 품번/확인번호가 비어 있습니다.")
        result = _clean_text(row.get("결과")).upper()
        note = _clean_text(row.get("구간정보"))
        size = _clean_text(row.get("관경"))
        quantity = _clean_text(row.get("수량"))
        notes = [note] if note else []
        if size and size not in note:
            notes.append(size)
        if re.fullmatch(r"\d+(?:\.0+)?", quantity) and not _PART_QUANTITY.search(note):
            notes.append(f"{quantity.split('.')[0]}EA")
        inspections.append({
            "확인번호": identifier,
            "합": "V" if result in ("합격", "ACC", "PASS") else "",
            "불": "V" if result in ("불합격", "REJ", "FAIL") else "",
            "비고": " / ".join(notes),
            **{field: _clean_text(row.get(field)) for field in UT_DETAIL_FIELDS},
        })

    def unique_values(key):
        return ", ".join(dict.fromkeys(value for row in rows if (value := _clean_text(row.get(key)))))

    from site_apps.central.src.services.procedure_revisions import with_latest_procedure_revision

    exam_date = fields.get("검사일자") or unique_values("Date")
    return {
        "client": context["client"],
        "code": context["standard"],
        "cover": {
            **dict.fromkeys(UT_COVER_FIELDS, ""),
            "발주처": fields.get("발주처") or context["customer"],
            "공사명": fields.get("공사명") or context["project"],
            "보고서 번호": fields.get("보고서 번호") or unique_values("성적서번호"),
            "품명": fields.get("품명") or context["item"],
            "재질": fields.get("재질") or context["material"],
            "도면/제작번호": fields.get("도면/제작번호") or unique_values("라인번호"),
            "두께": fields.get("두께") or unique_values("두께"),
            "적용규격 / 절차서 / 개정": with_latest_procedure_revision(context["code"], "UT", exam_date),
            "검사일자": exam_date,
            **{key: fields.get(key, "") for key in ("계약번호", "표면상태", "용접방법", "시험장비", "장비 일련번호")},
        },
        "rows": inspections,
    }


def read_ut_reports(source_path):
    """Keep sheets grouped by their original UT cover, including multi-report files."""
    reports = []
    current = None
    for rows in _iter_workbook_rows(Path(source_path)):
        def cell(row, col):
            return rows[row - 1][col - 1] if row <= len(rows) and col <= len(rows[row - 1]) else ""

        if any("projectname" in _compact(value) for value in (rows[7] if len(rows) > 7 else [])):
            current = None
            detail = _clean_text(cell(11, 10))
            code = next((match for match in ("ASME", "KS") if re.search(rf"\b{match}\b", detail, re.I)), "")
            number = _clean_text(cell(6, 12))
            if not number or not re.search(r"\bUT\b", number, re.I):
                continue
            current = {"code": code, "cover": {key: cell(row, col) for key, row, col in _COVER_FIELDS}, "rows": []}
            current["cover"]["발주처"] = _customer_from_report_rows(rows)
            reports.append(current)
        if current is None:
            continue
        for offset, row in enumerate(rows):
            headings = [_compact(value) for value in row]
            if not ({"acc", "rej"} <= set(headings) and any(value in ("identno", "identificationno") for value in headings)):
                continue
            location = next((i for i, value in enumerate(headings) if value.startswith("location")), None)
            if location is None:
                break
            if not current["cover"]["발주처"]:
                current["cover"]["발주처"] = _customer_from_report_rows(rows)
            has_class = "class" in headings
            identity = next(i for i, value in enumerate(headings) if value in ("identno", "identificationno"))
            for data in rows[offset + 2:]:
                def entry(index):
                    return data[index] if index < len(data) else None

                if any(marker in _compact(value) for value in data for marker in ("이하여백", "~blank~", "examinedby")):
                    break
                ident = _clean_text(entry(identity))
                if not ident:
                    continue
                result = dict(zip(_BEFORE_LOCATION, (ident, entry(headings.index("acc")), entry(headings.index("rej")))))
                if has_class:
                    result["분류"] = entry(headings.index("class"))
                result.update(zip(_FROM_LOCATION, (entry(location + i) for i in range(len(_FROM_LOCATION)))))
                current["rows"].append(result)
            break
    return reports


def _style_page(ws, last_column, *, landscape=False):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0 if landscape else 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:{get_column_letter(last_column)}{ws.max_row}"


def _set_cover_field_style(cover, index, label):
    cover.cell(index, 1, label).font = Font(name="맑은 고딕", bold=True, color="17365D")
    cover.merge_cells(start_row=index, start_column=2, end_row=index, end_column=5)
    cover.cell(index, 2).alignment = Alignment(vertical="center", wrap_text=True)
    cover.row_dimensions[index].height = 30


def make_ut_template(path, code):
    """Create a clean, unsigned template based on the observed 2025 UT layouts."""
    if code not in ("KS", "ASME"):
        raise ValueError("UT 양식 코드는 KS 또는 ASME여야 합니다.")
    workbook = openpyxl.Workbook()
    cover = workbook.active
    cover.title = "UT 갑지"
    body = workbook.create_sheet("UT 을지")
    headers = (*_BEFORE_LOCATION, "분류", *_FROM_LOCATION) if code == "KS" else (*_BEFORE_LOCATION, *_FROM_LOCATION)
    for ws, width in ((cover, 5), (body, len(headers))):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
        ws["A1"] = f"초음파탐상검사 성적서 ({code})"
        ws["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="17365D")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 32
    cover.column_dimensions["A"].width = 31
    for index, label in enumerate(UT_COVER_FIELDS, 3):
        _set_cover_field_style(cover, index, label)
    body["A2"] = "보고서 번호"
    body.merge_cells(start_row=2, start_column=2, end_row=2, end_column=len(headers))
    body["A3"] = "발주처"
    body.merge_cells(start_row=3, start_column=2, end_row=3, end_column=len(headers))
    for index, header in enumerate(headers, 1):
        cell = body.cell(4, index, header)
        cell.font = Font(name="맑은 고딕", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305680")
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        body.column_dimensions[cell.column_letter].width = 28 if header in ("확인번호", "위치 X / 소견", "비고") else 10
    body.row_dimensions[4].height = 25
    body.freeze_panes = "B5"
    body.print_title_rows = "1:4"
    _style_page(cover, 5)
    _style_page(body, len(headers), landscape=True)
    workbook.save(path)


def validate_ut_template(path, *, code=None):
    workbook = openpyxl.load_workbook(path, read_only=True)
    try:
        if not {"UT 갑지", "UT 을지"} <= set(workbook.sheetnames):
            raise ValueError("'UT 갑지'와 'UT 을지'가 있는 등록용 UT 양식을 선택해 주세요.")
        cover = workbook["UT 갑지"]
        labels = [cover.cell(row, 1).value for row in range(3, 3 + len(_COVER_FIELDS))]
        if labels != [label for label, _, _ in _COVER_FIELDS]:
            raise ValueError("UT 갑지의 항목 배치가 현재 앱 양식과 다릅니다.")
        title = _clean_text(cover["A1"].value)
        declared = re.search(r"\((ASME|KS)\)\s*$", title, re.I)
        if code and declared and declared.group(1).upper() != code:
            raise ValueError(f"선택한 행은 {code}이지만 양식은 {declared.group(1).upper()}입니다.")
        headers = {cell.value for cell in workbook["UT 을지"][4]}
        if not set((*_BEFORE_LOCATION, *_FROM_LOCATION)) <= headers:
            raise ValueError("UT 을지의 확인번호·합부·결함 정보 표를 확인해 주세요.")
    finally:
        workbook.close()


def write_ut_report(template_path, output_path, report, *, power_mode=False):
    if Path(output_path).resolve() == Path(template_path).resolve():
        raise ValueError("템플릿과 다른 파일에 저장해 주세요.")
    workbook = openpyxl.load_workbook(template_path)
    try:
        cover = workbook["UT 갑지"]
        body = workbook["UT 을지"]
        for index, label in enumerate(UT_COVER_FIELDS, 3):
            if label == "검사일자" and cover.cell(index, 1).value is None:
                _set_cover_field_style(cover, index, label)
            cover.cell(index, 2).value = report["cover"].get(label) or None
        body["B2"] = report["cover"].get("보고서 번호")
        body["A3"] = "발주처"
        body["B3"] = report["cover"].get("발주처")
        headers = [cell.value for cell in body[4]]
        omitted = set(UT_DETAIL_FIELDS) - set(headers)
        if any(row.get(field) for row in report["rows"] for field in omitted):
            raise ValueError("선택한 UT 양식에 일부 을지 입력란이 없습니다. 양식과 입력값을 확인해 주세요.")
        for old_row in body.iter_rows(min_row=5, max_col=len(headers)):
            for cell in old_row:
                if not isinstance(cell, MergedCell):
                    cell.value = None
        line = Side(style="thin", color="D5DFEA")
        for row_number, result in enumerate(report["rows"], 5):
            for column, header in enumerate(headers, 1):
                value = result.get(header)
                cell = body.cell(row_number, column)
                if isinstance(cell, MergedCell):
                    raise ValueError(f"UT 을지 {row_number}행의 병합된 결과 칸을 확인해 주세요.")
                cell.value = value if value != "" else None
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = Border(bottom=line)
                cell.font = Font(name="맑은 고딕", size=10)
            body.row_dimensions[row_number].height = 30
        _style_page(cover, 5)
        _style_page(body, len(headers), landscape=True)
        if power_mode:
            from .power_print import print_table
            from .smb_output import save_new_workbook
            print_table(cover, header=None, landscape=False)
            print_table(body, header=4, repeat_from=1)
            save_new_workbook(workbook, output_path)
        else:
            workbook.save(output_path)
    finally:
        workbook.close()
