"""Label-aware, merged-cell-safe Excel template filler for multi-site MT/PT reports.

Designed for Seoul Inspection / Inspect standard forms (``MT.xlsx``, ``PT.xlsx``,
and client-specific ``.xlsx`` templates converted from existing issued reports).
Never inserts scanned signatures.
"""
from __future__ import annotations

import os
import re
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

import openpyxl


def smb_report_context(rows, mode, catalog, selected_item=None):
    """Resolve cover and template identity from the rows actually selected for output."""
    from site_apps.central.src.services.report_catalog_service import _extract_standard_from_text

    def values(*keys):
        return list(dict.fromkeys(
            str(value).strip()
            for row in rows
            if (value := next((row.get(key) for key in keys if str(row.get(key) or "").strip()), ""))
        ))

    companies = values("Company", "_source_contractor")
    details = values("Code")
    names = values("TestItem", "Test Item")
    if len(companies) > 1 or len(details) > 1:
        raise ValueError("업체 또는 적용규격이 다른 행이 선택됐습니다. 같은 업체와 적용규격의 행을 선택하세요.")
    company = companies[0] if companies else ""
    detail = details[0] if details else ""
    name = names[0] if len(names) == 1 else ""
    selected = selected_item or {}
    if (
        (company and company.casefold() != str(selected.get("client") or "").strip().casefold())
        or (names and (not name or name.casefold() != str(selected.get("item_name") or "").strip().casefold()))
        or (detail and _extract_standard_from_text(detail) != str(selected.get("standard") or "").upper())
        or (selected.get("method") and selected["method"] != mode)
    ):
        selected = {}
    company = company or str(selected.get("client") or "").strip()
    detail = detail or str(selected.get("code_detail") or "").strip()
    code = _extract_standard_from_text(detail) or str(selected.get("standard") or "").strip()
    matching = [
        item for item in catalog.get("items", [])
        if item.get("from_report") and item.get("method") == mode
        and company and str(item.get("client") or "").strip().casefold() == company.casefold()
        and name and str(item.get("item_name") or "").strip().casefold() == name.casefold()
        and detail and str(item.get("code_detail") or "").strip().casefold() == detail.casefold()
    ]

    def confirmed(field):
        if selected.get(field):
            return str(selected[field]).strip()
        choices = {str(item[field]).strip() for item in matching if item.get(field)}
        return next(iter(choices)) if len(choices) == 1 else ""

    return {
        "client": company, "standard": code, "code": detail,
        "customer": confirmed("customer"), "project": confirmed("project_name"),
        "item": name or (", ".join(names) if names else confirmed("item_name")),
        "material": ", ".join(values("Material", "Mat")) or confirmed("material"),
    }


def _top_left_coord(ws, row: int, col: int) -> tuple[int, int]:
    """Return top-left (row, col) if (row, col) is inside a merged range."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.min_row, rng.min_col
    return row, col


def _safe_write(ws, row: int, col: int, value: Any) -> None:
    r, c = _top_left_coord(ws, row, col)
    ws.cell(r, c).value = value


def _cell_text(ws, row: int, col: int) -> str:
    val = ws.cell(row, col).value
    return "" if val is None else str(val).strip()


def _find_label_pos(ws, keywords: tuple[str, ...], *, max_row: int = 44, max_col: int = 20) -> tuple[int, int] | None:
    for r in range(1, min(max_row, ws.max_row) + 1):
        for c in range(1, min(max_col, ws.max_column) + 1):
            compact = re.sub(r"\s+", "", _cell_text(ws, r, c))
            if not compact:
                continue
            if any(k in compact for k in keywords):
                return r, c
    return None


def _write_below_or_right(ws, r: int, c: int, value: str, *, prefer_right: bool = False) -> None:
    if not value:
        return
    if prefer_right:
        # Look for first empty or value cell to the right outside this merged label
        tr, tc = _top_left_coord(ws, r, c)
        max_col = tc
        for rng in ws.merged_cells.ranges:
            if rng.min_row == tr and rng.min_col == tc:
                max_col = rng.max_col
                break
        _safe_write(ws, r, max_col + 1, value)
        return
    # Prefer row directly below the label's merged range
    tr, tc = _top_left_coord(ws, r, c)
    max_row = tr
    for rng in ws.merged_cells.ranges:
        if rng.min_row == tr and rng.min_col == tc:
            max_row = rng.max_row
            break
    _safe_write(ws, max_row + 1, tc, value)


def _result_table(ws):
    position = _find_label_pos(ws, ("IdentificationNo", "확인번호"), max_row=34)
    if not position:
        return None
    header, ident = position
    acc = rej = interpretation = None
    for row in (header, header + 1):
        for col in range(1, ws.max_column + 1):
            label = re.sub(r"\s+", "", _cell_text(ws, row, col))
            if acc is None and label in ("Acc", "합", "합격"):
                acc = col
            elif rej is None and label in ("Rej", "불", "불합격"):
                rej = col
            elif interpretation is None and ("Interpretation" in label or label == "판정"):
                interpretation = col

    start = header + 1
    if "확인번호" in re.sub(r"\s+", "", _cell_text(ws, start, ident)):
        start += 1
    end = start + 7
    for row in range(start, min(ws.max_row, start + 20) + 1):
        line = " ".join(_cell_text(ws, row, col) for col in range(1, ws.max_column + 1))
        if any(label in line for label in ("Sketch", "Examined by", "검사자", "시         험")):
            end = row - 1
            break
    return start, end, ident, acc, rej, interpretation


def _write_result_page(ws, table, rows):
    start, end, ident, acc, rej, interpretation = table
    for row in range(start, end + 1):
        for col in filter(None, (ident, acc, rej, interpretation)):
            _safe_write(ws, row, col, None)
    for row, (identifier, item) in enumerate(rows, start):
        _safe_write(ws, row, ident, identifier)
        result = str(item.get("Result") or item.get("결과") or "").strip().upper()
        rejected = result in ("REJ", "REJECT", "REJECTED", "FAIL", "불합격") or bool(str(item.get("Rej") or "").strip())
        accepted = result in ("ACC", "ACCEPT", "ACCEPTED", "PASS", "합격") or bool(str(item.get("Acc") or "").strip())
        if rejected and rej:
            _safe_write(ws, row, rej, "V")
        elif accepted and acc:
            _safe_write(ws, row, acc, "V")
        note = str(item.get("Remarks") or item.get("구간정보") or "").strip()
        if interpretation and note:
            _safe_write(ws, row, interpretation, note)
    if interpretation and start + len(rows) <= end:
        _safe_write(ws, start + len(rows), interpretation, "- 이   하  여  백 -")


def _copy_result_page(wb, cover, page_number):
    page = wb.copy_worksheet(cover)
    page.title = f"결과 계속지 {page_number}"
    wb.move_sheet(page, offset=page_number - len(wb.worksheets))
    page.print_area = cover.print_area.rsplit("!", 1)[-1] if cover.print_area else None
    page.print_title_rows = cover.print_title_rows
    page.print_title_cols = cover.print_title_cols
    page.HeaderFooter = deepcopy(cover.HeaderFooter)
    for image in cover._images:
        page.add_image(deepcopy(image))
    return page


def _number_pages(wb):
    pages = wb.worksheets
    for number, page in enumerate(pages, 1):
        for row in page.iter_rows(max_row=5):
            if not any(str(cell.value or "").strip().casefold() == "page" for cell in row):
                continue
            cells = [cell for cell in row if cell.value is not None]
            for index, cell in enumerate(cells):
                value = str(cell.value).strip().casefold()
                if value == "of" and 0 < index < len(cells) - 1:
                    cells[index - 1].value = number
                    cells[index + 1].value = len(pages)
                    break
                if re.fullmatch(r"\d+\s+of", value) and index + 1 < len(cells):
                    cell.value = f"{number}    of"
                    cells[index + 1].value = len(pages)
                    break
            break


def fill_smb_label_template(
    template_path: str,
    output_path: str,
    *,
    meta: dict[str, str],
    rows: list[dict[str, Any]],
    checked_cells=(),
    condition_cells: dict[str, str | int | float] | None = None,
) -> str:
    """Fill a Seoul Inspection / Inspect MT or PT .xlsx template by label detection."""
    keep_vba = os.path.splitext(template_path)[1].lower() == ".xlsm"
    wb = openpyxl.load_workbook(template_path, keep_vba=keep_vba)
    ws = wb.worksheets[0]
    for address in checked_cells:
        if ws[address].value != "□":
            raise ValueError(f"양식에서 검사조건 체크 칸을 확인할 수 없습니다: {address}")
        ws[address] = "■"
    for address, value in (condition_cells or {}).items():
        current = ws[address].value
        if current not in (None, "") and not (address == "J13" and current == "Maker  제조자 :"):
            raise ValueError(f"양식에서 검사조건 입력 칸을 확인할 수 없습니다: {address}")
        ws[address] = value

    # 1) Cover header metadata
    if meta.get("customer"):
        for page in wb.worksheets:
            customer_pos = _find_label_pos(page, ("Customer", "발주처"), max_row=10)
            if customer_pos:
                _write_below_or_right(page, *customer_pos, meta["customer"], prefer_right=True)

    rep_pos = _find_label_pos(ws, ("ReportNo", "보고서번호"), max_row=10)
    if rep_pos and meta.get("report_no"):
        _write_below_or_right(ws, *rep_pos, meta["report_no"], prefer_right=True)

    proj_pos = _find_label_pos(ws, ("ProjectName", "공사명"), max_row=14)
    if proj_pos and meta.get("project"):
        _write_below_or_right(ws, *proj_pos, meta["project"])

    item_pos = _find_label_pos(ws, ("ItemName", "품명"), max_row=14)
    if item_pos and meta.get("item"):
        _write_below_or_right(ws, *item_pos, meta["item"])

    dwg_pos = _find_label_pos(ws, ("Dwg.도면", "Mfg.No", "도면/"), max_row=14)
    if dwg_pos and meta.get("dwg"):
        _write_below_or_right(ws, *dwg_pos, meta["dwg"])

    mat_pos = _find_label_pos(ws, ("Material재질", "Material", "재질"), max_row=14)
    if mat_pos and meta.get("material"):
        _write_below_or_right(ws, *mat_pos, meta["material"])

    thk_pos = _find_label_pos(ws, ("Thickness두께", "Thickness", "두께"), max_row=14)
    if thk_pos and meta.get("thickness"):
        _write_below_or_right(ws, *thk_pos, meta["thickness"])

    code_pos = _find_label_pos(ws, ("Code규격", "Procedure절차서", "규격/절차서"), max_row=28)
    if code_pos and meta.get("code"):
        _write_below_or_right(ws, *code_pos, meta["code"])

    date_pos = _find_label_pos(ws, ("DateofExamination", "시험일자"), max_row=44)
    if date_pos and meta.get("exam_date"):
        _write_below_or_right(ws, *date_pos, meta["exam_date"])

    table = _result_table(ws)
    if rows and (not table or table[0] > table[1]):
        wb.close()
        raise ValueError("성적서 양식에 쓸 수 있는 검사 결과표를 찾지 못했습니다.")

    identified_rows = []
    for index, item in enumerate(rows, 1):
        identifier = next((
            str(item.get(key) or "").strip()
            for key in ("Joint", "Joint No.", "Dwg", "Line No.", "Test Item", "TestItem")
            if str(item.get(key) or "").strip()
        ), "")
        if not identifier:
            wb.close()
            raise ValueError(f"{index}번째 검사 행의 확인번호·도면번호·품명을 확인해 주세요.")
        identified_rows.append((identifier, item))

    original_pages = wb.worksheets
    source_indices = {page: index for index, page in enumerate(original_pages, 1)}
    if table:
        capacity = table[1] - table[0] + 1
        if capacity > 0:
            last_page = max(1, (len(identified_rows) + capacity - 1) // capacity)
            result_pages = [ws]
            for page_number in range(2, last_page + 1):
                page = _copy_result_page(wb, ws, page_number)
                result_pages.append(page)
                source_indices[page] = 1
            for page_index, page in enumerate(result_pages):
                start = page_index * capacity
                _write_result_page(page, table, identified_rows[start:start + capacity])
            if last_page > 1:
                _number_pages(wb)

    from site_apps.central.src.services.xlsx_footer_graphics import restore_footer_graphics

    target = Path(output_path)
    if target.resolve() == Path(template_path).resolve():
        wb.close()
        raise ValueError("성적서를 양식 파일과 다른 위치에 저장해 주세요.")
    target.parent.mkdir(parents=True, exist_ok=True)
    page_sources = {index: source_indices[page] for index, page in enumerate(wb.worksheets, 1)}
    with TemporaryDirectory(dir=target.parent) as directory:
        staged = Path(directory) / target.name
        try:
            wb.save(staged)
        finally:
            wb.close()
        restore_footer_graphics(template_path, staged, sheet_sources=page_sources)
        os.replace(staged, target)
    return output_path
