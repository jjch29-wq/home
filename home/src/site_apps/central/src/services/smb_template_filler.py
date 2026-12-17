"""Label-aware, merged-cell-safe Excel template filler for multi-site MT/PT reports.

Designed for Seoul Inspection / Inspect standard forms (``MT.xlsx``, ``PT.xlsx``,
and client-specific ``.xlsx`` templates converted from existing issued reports).
Never inserts scanned signatures.
"""
from __future__ import annotations

import json
import os
import re
from copy import copy, deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

import openpyxl
from openpyxl.utils.cell import range_boundaries
from site_apps.central.src.services.report_inspection import inspector_name


def split_procedure_revision(code):
    code = str(code or "").strip()
    match = re.search(r"\s*(?:\(\s*)?\bRev\.?\s*[:：]?\s*(\d+[A-Za-z]?)(?:\s*\))?\s*$", code, re.I)
    return (code[:match.start()].rstrip(), match.group(1)) if match else (code, "")


def procedure_revision_key(client, project, code):
    base, _ = split_procedure_revision(code)
    parts = [" ".join(str(value or "").split()).casefold() for value in (client, project, base)]
    return json.dumps(parts, ensure_ascii=False) if all(parts) else ""


def smb_report_context(rows, mode, catalog, selected_item=None, *, customer_hint="", project_hint=""):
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
    projects = values("_source_project")
    customers = values("_source_customer")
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

    identifiers = values("Joint", "Joint No.", "품번/확인번호")
    reference_item = selected if selected.get("from_report") else {}
    if not reference_item:
        def customer_key(value):
            value = str(value or "").replace("㈜", "").replace("(주)", "").replace("주식회사", "")
            return re.sub(r"\s+", "", value).casefold()

        customer = customer_key(customer_hint)
        same_customer = [
            item for item in matching if customer and customer_key(item.get("customer")) == customer
        ]
        candidates = same_customer or matching
        if len(candidates) == 1:
            reference_item = candidates[0]
    roots = catalog.get("source_roots") or []
    mt_reference = None
    if mode == "MT" and (reference_item or (company and identifiers and roots)):
        mt_reference = ({**reference_item, "client": company}, roots, identifiers)

    project = projects[0] if len(projects) == 1 else (
        str(project_hint or "").strip() or confirmed("project_name") if not projects else ""
    )
    project_customers = {
        str(item["customer"]).strip() for item in catalog.get("items", [])
        if item.get("from_report") and item.get("customer") and company and project
        and str(item.get("client") or "").strip().casefold() == company.casefold()
        and str(item.get("project_name") or "").strip().casefold() == project.casefold()
        and str(item["customer"]).strip()
    }
    if len(customers) == 1:
        customer = customers[0]
    elif len(project_customers) == 1:
        customer = next(iter(project_customers))
    elif project:
        matched_project = confirmed("project_name")
        customer = confirmed("customer") if project.casefold() == matched_project.casefold() else ""
    else:
        customer = confirmed("customer") if not projects and not customers else ""
    return {
        "client": company, "standard": code, "code": detail,
        "customer": customer, "project": project,
        "item": name or (", ".join(names) if names else confirmed("item_name")),
        "material": ", ".join(values("Material", "Mat")) or confirmed("material"),
        "mt_reference": mt_reference,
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


def _write_below_or_right(ws, r: int, c: int, value: str, *, prefer_right: bool = False):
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
        target = ws.cell(*_top_left_coord(ws, r, max_col + 1))
        target.value = value
        return target
    # Prefer row directly below the label's merged range
    tr, tc = _top_left_coord(ws, r, c)
    max_row = tr
    for rng in ws.merged_cells.ranges:
        if rng.min_row == tr and rng.min_col == tc:
            max_row = rng.max_row
            break
    _safe_write(ws, max_row + 1, tc, value)


def write_procedure_code(ws, code, revision=None):
    code_pos = _find_label_pos(ws, ("Code규격", "Procedure절차서", "규격/절차서"), max_row=28)
    if not code_pos or not str(code or "").strip():
        return False
    if code_pos:
        code_text, embedded_revision = split_procedure_revision(code)
        revision = str(embedded_revision if revision is None else revision).strip()
        rev_col = next((column for column in range(code_pos[1] + 1, ws.max_column + 1)
                        if re.fullmatch(r"Rev\.?|Revision|개정번호", _cell_text(ws, code_pos[0], column), re.I)), None)
        merged_rev_row = None
        if rev_col is None and re.search(r"\bRev\.?\s*$", _cell_text(ws, *code_pos), re.I):
            _, code_col = code_pos
            header_span = next((area for area in ws.merged_cells.ranges
                                if (area.min_row, area.min_col) == code_pos), None)
            if header_span is not None:
                value_row = header_span.max_row + 1
                body_span = next((area for area in ws.merged_cells.ranges
                                  if (area.min_row, area.min_col) == (value_row, code_col)), None)
                if body_span is not None and body_span.max_col + 1 == header_span.max_col:
                    rev_col = header_span.max_col
                    merged_rev_row = value_row
        if revision and rev_col:
            _write_below_or_right(ws, *code_pos, code_text)
            value = int(revision) if revision.isdigit() and str(int(revision)) == revision else revision
            if merged_rev_row is not None:
                _safe_write(ws, merged_rev_row, rev_col, value)
            else:
                _write_below_or_right(ws, code_pos[0], rev_col, value)
        else:
            _write_below_or_right(ws, *code_pos, f"{code_text} (Rev. {revision})" if revision else code_text)
    return True


def _result_table(ws):
    position = _find_label_pos(ws, ("IdentificationNo", "확인번호"), max_row=34)
    if not position:
        return None
    header, ident = position
    acc = rej = interpretation = remarks = class_col = None
    for row in (header, header + 1):
        for col in range(1, ws.max_column + 1):
            label = re.sub(r"\s+", "", _cell_text(ws, row, col))
            if acc is None and label in ("Acc", "합", "합격"):
                acc = col
            elif rej is None and label in ("Rej", "불", "불합격"):
                rej = col
            elif interpretation is None and ("Interpretation" in label or label == "판정"):
                interpretation = col
            elif remarks is None and label.casefold() in ("remarks", "remark", "비고"):
                remarks = col
            elif class_col is None and label.casefold() in ("class", "분류"):
                class_col = col

    start = header + 1
    if "확인번호" in re.sub(r"\s+", "", _cell_text(ws, start, ident)):
        start += 1
    end = start + 7
    scan_end = min(ws.max_row, start + 20)
    if ws.print_area:
        try:
            _, _, _, last_print_row = range_boundaries(ws.print_area.rsplit("!", 1)[-1])
            scan_end = min(ws.max_row, max(scan_end, last_print_row or 0))
        except ValueError:
            pass
    for row in range(start, scan_end + 1):
        line = " ".join(_cell_text(ws, row, col) for col in range(1, ws.max_column + 1))
        if any(label in line for label in ("Sketch", "Examined by", "검사자", "시         험")):
            end = row - 1
            break
    return start, end, ident, acc, rej, interpretation, remarks, class_col


def _entered_result_class(item):
    for key in ("Class", "분류"):
        value = item.get(key)
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""


def _write_result_page(ws, table, rows, *, default_class=None, center_identifiers=False):
    start, end, ident, acc, rej, interpretation, remarks, class_col = table
    write_class = class_col is not None and (
        default_class is not None or any(_entered_result_class(item) != "" for _, item in rows)
    )
    for row in range(start, end + 1):
        for col in filter(None, (ident, acc, rej, interpretation, remarks)):
            _safe_write(ws, row, col, None)
        if write_class:
            _safe_write(ws, row, class_col, None)
    for row, (identifier, item) in enumerate(rows, start):
        _safe_write(ws, row, ident, identifier)
        if center_identifiers:
            target = ws.cell(*_top_left_coord(ws, row, ident))
            alignment = copy(target.alignment)
            alignment.horizontal = "center"
            alignment.vertical = "center"
            target.alignment = alignment
        if write_class:
            value = _entered_result_class(item)
            if value == "":
                value = default_class
            elif re.fullmatch(r"0|[1-9][0-9]{0,8}", value):
                value = int(value)
            _safe_write(ws, row, class_col, value)
        result = str(item.get("Result") or item.get("결과") or "").strip().upper()
        rejected = result in ("REJ", "REJECT", "REJECTED", "FAIL", "불합격") or bool(str(item.get("Rej") or "").strip())
        accepted = result in ("ACC", "ACCEPT", "ACCEPTED", "PASS", "합격") or bool(str(item.get("Acc") or "").strip())
        if rejected and rej:
            _safe_write(ws, row, rej, "V")
        elif accepted and acc:
            _safe_write(ws, row, acc, "V")
        explicit_note = str(item.get("Interpretation") or item.get("구간정보") or "").strip()
        original_remark = str(item.get("Remarks") or "").strip()
        note = explicit_note or original_remark
        if interpretation and note:
            _safe_write(ws, row, interpretation, note)
        if remarks:
            size = str(item.get("NPS") or item.get("Size") or item.get("관경") or "").strip()
            size = re.sub(r"(?<=\d)\s*[xX×]\s*(?=\d)", "×", size)
            quantity = item.get("Quantity")
            if quantity is None or str(quantity).strip() == "":
                quantity = item.get("수량")
            quantity = "" if quantity is None else str(quantity).strip()
            quantity_match = re.fullmatch(r"(\d+(?:\.\d+)?)(?:\s*ea)?", quantity, re.I)
            if quantity_match:
                quantity = f"{quantity_match[1]}EA"
            lines = [value for value in (
                original_remark if explicit_note and original_remark != explicit_note else "",
                size,
                quantity,
            ) if value]
            if lines:
                _safe_write(ws, row, remarks, " / ".join(" ".join(value.split()) for value in lines))
                r, c = _top_left_coord(ws, row, remarks)
                target = ws.cell(r, c)
                alignment = copy(target.alignment)
                alignment.wrap_text = False
                alignment.shrink_to_fit = True
                target.alignment = alignment
    if interpretation and start + len(rows) <= end:
        _safe_write(ws, start + len(rows), interpretation, "- 이   하  여  백 -")


def _connect_mt_result_borders(ws, table):
    """Continue the MT result header's side borders and dividers through the results."""
    start, end, ident, acc, rej, interpretation, remarks, class_col = table
    if not all((ident, acc, rej, interpretation)):
        return
    if not _find_label_pos(ws, ("REPORTOFMAGNETICPARTICLEEXAMINATION",), max_row=5):
        return
    header = next((row for row in (start - 2, start - 1)
                   if _cell_text(ws, row, acc).casefold() == "acc"), None)
    if header is None:
        return
    if not class_col or not remarks:
        return

    right_edge = max(
        (area.max_col for area in ws.merged_cells.ranges
         if area.min_col == remarks and area.min_row < start and area.max_row >= header),
        default=remarks,
    )
    border_edges = [((ident, "left"),), ((right_edge, "right"),)]
    border_edges.extend(
        ((boundary - 1, "right"), (boundary, "left"))
        for boundary in (acc, rej, class_col, interpretation, remarks)
    )
    for edges in border_edges:
        divider = next(
            (side for row in range(start - 1, header - 1, -1)
             for col, edge in edges
             if (side := getattr(ws.cell(row, col).border, edge)) is not None and side.style),
            None,
        )
        if divider is None:
            continue
        for row in range(start, end + 1):
            for col, edge in edges:
                # Excel and openpyxl derive a merged range's edge from its anchor.
                for r, c in {(row, col), _top_left_coord(ws, row, col)}:
                    cell = ws.cell(r, c)
                    border = copy(cell.border)
                    setattr(border, edge, divider)
                    cell.border = border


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


def _number_pages(wb, total_pages=None):
    pages = wb.worksheets
    total = len(pages) if total_pages is None else int(total_pages)
    changed = False
    for number, page in enumerate(pages, 1):
        for row in page.iter_rows(max_row=5):
            if not any(str(cell.value or "").strip().casefold() == "page" for cell in row):
                continue
            cells = [cell for cell in row if cell.value is not None]
            for index, cell in enumerate(cells):
                value = str(cell.value).strip().casefold()
                if value == "of" and 0 < index < len(cells) - 1:
                    if cells[index - 1].value != number:
                        cells[index - 1].value = number
                        changed = True
                    if cells[index + 1].value != total:
                        cells[index + 1].value = total
                        changed = True
                    break
                if re.fullmatch(r"\d+\s+of", value) and index + 1 < len(cells):
                    new_label = f"{number}    of"
                    if cell.value != new_label:
                        cell.value = new_label
                        changed = True
                    if cells[index + 1].value != total:
                        cells[index + 1].value = total
                        changed = True
                    break
            break
    return changed


def update_report_page_total(report_path, total_pages):
    """Update an already generated report so its ``of`` value includes photo pages."""
    from site_apps.central.src.services.xlsx_footer_graphics import restore_footer_graphics

    report_path = Path(report_path)
    workbook = openpyxl.load_workbook(report_path)
    try:
        report_pages = len(workbook.worksheets)
        if not _number_pages(workbook, total_pages=total_pages):
            return report_pages
        with TemporaryDirectory(dir=report_path.parent) as folder:
            staged = Path(folder, report_path.name)
            workbook.save(staged)
            workbook.close()
            restore_footer_graphics(report_path, staged)
            os.replace(staged, report_path)
        return report_pages
    finally:
        workbook.close()


def registered_mt_photos(rows, history_path):
    """Resolve only the selected MT rows' photos inside the active profile."""
    if not history_path:
        return []
    history_path = Path(history_path).resolve()
    if not history_path.is_file():
        return []
    photo_root = (history_path.parent / "process_photos").resolve()
    with history_path.open(encoding="utf-8-sig") as stream:
        history = json.load(stream)

    def key(line, joint):
        line = _mt_identifier(line or "")
        return ("" if line in ("n/a", "na", "-") else line, _mt_identifier(joint or ""))

    found = {}
    for row in rows:
        source = row.get("_source_path")
        if source and Path(source).resolve() != history_path:
            continue
        date = str(row.get("Date") or "")[:10]
        selected_key = key(row.get("Dwg") or row.get("Line No."), row.get("Joint") or row.get("Joint No."))
        if not date or not selected_key[1]:
            continue
        for photo in history.get(date, {}).get("process_photos", []):
            if str(photo.get("process", "")).strip().upper() != "MT":
                continue
            if key(photo.get("line_no"), photo.get("joint_no")) != selected_key:
                continue
            path = (history_path.parent / str(photo.get("file_path") or "")).resolve()
            if path.is_relative_to(photo_root / date) and path.is_file():
                found[path] = None
    return list(found)


def _attach_mt_photo_pages(wb, photos, source_indices, meta):
    from openpyxl.drawing.image import Image

    photo_sheet = next((page for page in wb.worksheets[1:]
                        if any(str(area) == "A8:X42" for area in page.merged_cells.ranges)), None)
    if photo_sheet is None:
        raise ValueError("이 MT 양식에서 공정사진을 넣을 사진 페이지를 찾을 수 없습니다.")
    pages = [photo_sheet]
    for index in range(1, len(photos)):
        page = _copy_result_page(wb, photo_sheet, len(wb.worksheets) + 1)
        page.title = f"공정사진 {index + 1}"
        source_indices[page] = source_indices[photo_sheet]
        pages.append(page)
    for page, path in zip(pages, photos):
        image = Image(path)
        height = sum(page.row_dimensions[row].height or page.sheet_format.defaultRowHeight
                     for row in range(9, 41)) * 96 / 72
        scale = min(560 / image.width, height / image.height, 1)
        image.width *= scale
        image.height *= scale
        page.add_image(image, "B9")
        report_label = _find_label_pos(page, ("ReportNo", "보고서번호"), max_row=10)
        if report_label and meta.get("report_no"):
            _write_below_or_right(page, *report_label, meta["report_no"], prefer_right=True)
    _number_pages(wb)


MT_PARTICLE_MAKERS = ('NAWOO', 'GSCHEM')
MT_PARTICLE_MAKER_FIELDS = ('J13', 'T13')


def mt_condition_fields(ws):
    """Read the inspection controls from the MT cover, above the result table."""
    checks = []
    for row in ws.iter_rows(min_row=12, max_row=26):
        for cell in row:
            value = cell.value
            if not isinstance(value, str) or not re.search("[□■]", value):
                continue
            for index, match in enumerate(re.finditer(r"([□■])([^□■]*)", value)):
                label = match[2].strip()
                if not label and value.strip() in ("□", "■"):
                    label = _cell_text(ws, cell.row, cell.column + 1)
                if label:
                    checks.append((cell.coordinate, index, label, match[1] == "■"))
    equipment = {}
    for row, keyword, label in (
        (13, "Maker", "장비 제조사"),
        (14, "Model", "장비 형식"),
        (15, "Sr.", "장비 일련번호"),
    ):
        if _cell_text(ws, row, 2).startswith(keyword):
            r, c = _top_left_coord(ws, row, 4)
            if (r, c) == (row, 4):
                equipment[f"D{row}"] = (label, _cell_text(ws, row, 4))
    if _cell_text(ws, 16, 12).casefold().startswith("black light"):
        for row, keyword, label in (
            (17, "maker", "자외선등 제조사"),
            (18, "model", "자외선등 형식"),
            (19, "intensity", "자외선등 강도"),
        ):
            if (
                _cell_text(ws, row, 12).casefold().startswith(keyword)
                and _top_left_coord(ws, row, 15) == (row, 15)
            ):
                equipment[f"O{row}"] = (label, _cell_text(ws, row, 15))
    particle_maker = _cell_text(ws, 13, 10)
    if (_cell_text(ws, 12, 10).casefold() == 'magnetic particle'
            and particle_maker.casefold().startswith('maker') and ':' in particle_maker):
        equipment['J13'] = ('자분 약품 제조자', particle_maker.partition(':')[2].strip())
    if (_cell_text(ws, 12, 17).casefold() == 'magnetic particle color'
            and _cell_text(ws, 13, 17).casefold().startswith('maker')
            and _top_left_coord(ws, 13, 20) == (13, 20)):
        equipment['T13'] = ('자분 색상 약품 제조자', _cell_text(ws, 13, 20))
    for row, col, heading, label in (
        (11, 10, "surface condition", "표면상태"),
        (21, 2, "surface temp", "표면온도"),
        (21, 7, "magnetization spacing", "자화간격"),
        (21, 14, "magnetizing current", "자화전류 (Amp)"),
        (24, 10, "lifting power", "자화력"),
        (26, 10, "light intensity", "조도 (lx)"),
    ):
        if (
            _cell_text(ws, row - 1, col).casefold().startswith(heading)
            and _top_left_coord(ws, row, col) == (row, col)
        ):
            cell = ws.cell(row, col)
            equipment[cell.coordinate] = (label, _cell_text(ws, row, col))
    lift_unit = _cell_text(ws, 24, 14)
    if "J24" in equipment and _top_left_coord(ws, 24, 14) == (24, 14) and lift_unit.casefold() in ("kg", "lb", "lbs"):
        equipment["N24"] = ("자화력 단위", lift_unit)
    light_unit = _cell_text(ws, 26, 14)
    if (
        "J26" in equipment
        and _top_left_coord(ws, 26, 14) == (26, 14)
        and re.fullmatch(r"(?:lx|㏓)\s*(?:이하|이상|미만|초과)?", light_unit, re.I)
    ):
        equipment["N26"] = ("조도 단위·조건", light_unit)
    return checks, equipment


def mt_reference_conditions(reference, checks, equipment):
    """Find the catalog's source and read compatible inspection values."""
    from site_apps.central.src.services.report_catalog_service import parse_report_cover

    item, roots, *selection = reference
    identifiers = {_mt_identifier(value) for value in (selection[0] if selection else ())}

    def client_reports():
        paths = set()
        client = item.get("client")
        if not client:
            return paths
        for root in map(Path, roots):
            folders = {root / client}
            corp = item.get("corp")
            if corp:
                folders.add(root / corp / client)
            elif root.is_dir():
                folders.update(folder / client for folder in root.iterdir() if folder.is_dir())
            for folder in folders:
                if folder.is_dir():
                    paths.update(
                        candidate.resolve() for candidate in folder.rglob("*")
                        if candidate.suffix.lower() in (".xls", ".xlsx", ".xlsm")
                        and not candidate.name.startswith("~$")
                    )
        return paths

    path = Path(item.get("latest_report_path") or "")
    if identifiers:
        paths = client_reports()
        preferred = set()
        if path.is_file():
            preferred.add(path.resolve())
        else:
            number = _mt_report_number(item.get("latest_report_no") or "")
            if number:
                preferred = {
                    candidate for candidate in paths
                    if re.search(re.escape(number) + r"(?!\d)", _mt_report_number(candidate.stem))
                }
        if preferred:
            preferred_matches = [
                match for candidate in sorted(preferred)
                for match in _mt_conditions_from_file(candidate, checks, equipment, identifiers)
                if match[0] or match[1]
            ]
            if preferred_matches:
                if all(match == preferred_matches[0] for match in preferred_matches):
                    return preferred_matches[0]
                return {}, {}
        matches = []
        for candidate in sorted(paths - preferred):
            try:
                matches.extend(_mt_conditions_from_file(candidate, checks, equipment, identifiers))
            except Exception:
                continue
        if matches and all(match == matches[0] for match in matches):
            return matches[0]
        return {}, {}

    if not path.is_file():
        number = _mt_report_number(item.get("latest_report_no") or "")
        if not number:
            return {}, {}
        matches = set()
        candidates = set()
        for candidate in client_reports():
            filename = _mt_report_number(candidate.stem)
            if filename == number:
                matches.add(candidate)
            elif number in filename:
                candidates.add(candidate)
        if not matches:
            for candidate in candidates:
                try:
                    cover = parse_report_cover(candidate, corp_name=item.get("corp", ""), client_name=item["client"])
                except Exception:
                    continue
                if cover and _mt_report_number(cover.get("report_no")) == number:
                    matches.add(candidate)
        if len(matches) != 1:
            return {}, {}
        path = matches.pop()

    results = _mt_conditions_from_file(path, checks, equipment)
    try:
        return next(results, ({}, {}))
    finally:
        results.close()


def _mt_report_number(value):
    return re.sub(r"[^\w]|_", "", str(value)).casefold()


def _mt_identifier(value):
    return re.sub(r"\s+", "", str(value).replace("–", "-").replace("—", "-")).casefold()


def _mt_conditions_from_file(path, checks, equipment, identifiers=()):
    from site_apps.central.src.services.report_catalog_service import _iter_workbook_rows, _xlrd

    if path.suffix.lower() == ".xls" and _xlrd is None:
        from site_apps.central.src.services.template_library import convert_xls_to_xlsx

        with TemporaryDirectory() as directory:
            converted = Path(directory, "reference.xlsx")
            convert_xls_to_xlsx(str(path), str(converted))
            yield from _mt_conditions_from_file(converted, checks, equipment, identifiers)
        return

    rows = _iter_workbook_rows(path, max_rows=44 if identifiers else 26, max_cols=40)
    try:
        for page in rows:
            if not any("MAGNETIC PARTICLE EXAMINATION" in str(value).upper()
                       for row in page[:5] for value in row):
                continue
            if identifiers:
                found = {
                    _mt_identifier(value)
                    for row in page[27:] for value in row[:5] if value is not None
                }
                if not identifiers.issubset(found):
                    continue
            with_workbook = openpyxl.Workbook()
            try:
                sheet = with_workbook.active
                for row in page[:26]:
                    sheet.append(row)
                source_checks, source_equipment = mt_condition_fields(sheet)
            finally:
                with_workbook.close()

            def label_key(label):
                return re.sub(r"\s+", "", re.sub(r"^([AB]형)\s.*$", r"\1", label)).casefold()

            lookup = {(address, index, label_key(label)): state
                      for address, index, label, state in source_checks}
            yield (
                {(address, index): lookup[address, index, label_key(label)]
                 for address, index, label, _ in checks if (address, index, label_key(label)) in lookup},
                {address: value for address, (label, value) in source_equipment.items()
                 if address in equipment and equipment[address][0] == label},
            )
    finally:
        rows.close()


def fill_smb_label_template(
    template_path: str,
    output_path: str,
    *,
    meta: dict[str, str],
    rows: list[dict[str, Any]],
    checked_cells=(),
    condition_cells: dict[str, str | int | float] | None = None,
    mt_conditions=None,
    default_class=None,
    photos=(),
) -> str:
    """Fill a Seoul Inspection / Inspect MT or PT .xlsx template by label detection."""
    keep_vba = os.path.splitext(template_path)[1].lower() == ".xlsm"
    wb = openpyxl.load_workbook(template_path, keep_vba=keep_vba)
    ws = wb.worksheets[0]
    if mt_conditions is not None:
        states, equipment_values = mt_conditions
        checks, equipment = mt_condition_fields(ws)
        for address in dict.fromkeys(address for address, *_ in checks):
            indexes = iter(range(ws[address].value.count("□") + ws[address].value.count("■")))
            ws[address] = re.sub(
                "[□■]",
                lambda match: {True: "■", False: "□"}.get(
                    states.get((address, next(indexes))), match[0],
                ),
                ws[address].value,
            )
        for address in equipment:
            if address in equipment_values:
                value = equipment_values[address]
                if address == 'J13':
                    label = str(ws[address].value).partition(':')[0].rstrip()
                    ws[address] = f'{label} : {value}'.rstrip()
                else:
                    ws[address] = value or None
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

    write_procedure_code(ws, meta.get("code"), meta.get("revision"))

    date_pos = _find_label_pos(ws, ("DateofExamination", "시험일자"), max_row=44)
    if date_pos and meta.get("exam_date"):
        _write_below_or_right(ws, *date_pos, meta["exam_date"])
    for key, labels, korean in (
        ("examiner", ("Examinedby",), {"검사자"}),
        ("approver", ("Approvedby",), {"책임자", "승인자"}),
    ):
        if meta.get(key) or meta.get(f"{key}_grade"):
            position = _find_label_pos(ws, labels, max_row=65)
            if position:
                row, col = position
                next_label = re.sub(r"\s+", "", _cell_text(ws, row + 1, col)).rstrip(":：")
                if next_label in korean:
                    position = (row + 1, col)
                name = inspector_name(meta.get(key))
                compact_name = re.sub(r"\s+", "", name)
                if re.fullmatch(r"[가-힣]{2,5}", compact_name):
                    name = " ".join(compact_name)
                target = _write_below_or_right(ws, *position, name, prefer_right=True)
                if target is not None:
                    font = copy(target.font)
                    font.sz = max(font.sz or 0, 11)
                    target.font = font
                grade = meta.get(f"{key}_grade")
                if grade:
                    for grade_row in dict.fromkeys((position[0], row)):
                        grade_col = next(
                            (c for c in range(col + 1, ws.max_column + 1)
                             if re.sub(r"\s+", "", _cell_text(ws, grade_row, c)).rstrip(":：").casefold()
                             in {"등급", "level"}),
                            None,
                        )
                        if grade_col is not None:
                            _write_below_or_right(ws, grade_row, grade_col, grade, prefer_right=True)
                            break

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
            continuation, continuation_table = None, None
            for page in original_pages[1:]:
                if "을" not in page.title and "계속지" not in page.title:
                    continue
                candidate = _result_table(page)
                if candidate and candidate[0] <= candidate[1] and all(candidate[2:6]):
                    continuation, continuation_table = page, candidate
                    break

            _write_result_page(ws, table, identified_rows[:capacity], default_class=default_class)
            _connect_mt_result_borders(ws, table)
            remaining = identified_rows[capacity:]
            if continuation is not None and not remaining:
                wb.remove(continuation)

            if remaining:
                layout = continuation if continuation is not None else ws
                page_table = continuation_table if continuation_table is not None else table
                page_capacity = page_table[1] - page_table[0] + 1
                pages = []
                for offset in range(0, len(remaining), page_capacity):
                    if offset == 0 and continuation is not None:
                        page = continuation
                        wb.move_sheet(page, offset=1 - wb.index(page))
                    else:
                        page = _copy_result_page(wb, layout, 2 + len(pages))
                        source_indices[page] = source_indices[layout]
                    pages.append((page, remaining[offset:offset + page_capacity]))
                for page, records in pages:
                    if continuation is not None and meta.get("report_no"):
                        label = _find_label_pos(page, ("ReportNo", "보고서번호"), max_row=10)
                        if label:
                            _write_below_or_right(page, *label, meta["report_no"], prefer_right=True)
                    _write_result_page(
                        page, page_table, records, default_class=default_class,
                        center_identifiers=mt_conditions is not None or default_class is not None,
                    )
                    _connect_mt_result_borders(page, page_table)
            _number_pages(wb)
    if photos:
        _attach_mt_photo_pages(wb, photos, source_indices, meta)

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
