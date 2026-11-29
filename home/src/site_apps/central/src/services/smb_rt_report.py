"""Populate the registered SMB KS radiographic report without central RT defaults."""
from pathlib import Path
from tempfile import TemporaryDirectory
import os

from openpyxl import load_workbook

from site_apps.central.src.services.smb_template_filler import _copy_result_page, _top_left_coord
from site_apps.central.src.services.xlsx_footer_graphics import restore_footer_graphics


KS_RT_LAYOUT = "NDTPRO_RT_MANUAL_ONLY"
COVER_FIELDS = {
    "customer": ("N4", "발주처"), "report_no": ("N6", "보고서 번호"),
    "project": ("C8", "공사명"), "item": ("L8", "품명"),
    "material": ("C9", "재질"), "drawing": ("L9", "도면번호"),
    "thickness": ("M14", "부재 두께"), "exam_date": ("K44", "검사일자"),
    "procedure": ("L30", "절차서"), "code": ("L31", "적용규격"),
    "activity": ("D18", "선원 방사능"), "source_serial": ("H18", "선원 일련번호"),
    "exposure": ("G22", "노출시간"), "film": ("D25", "필름 종류"),
    "density": ("C29", "농도"), "sensitivity": ("L29", "감도"),
}


def _set_text(sheet, address, value):
    cell = sheet[address]
    cell = sheet.cell(*_top_left_coord(sheet, cell.row, cell.column))
    cell.value = str(value).strip() if value is not None else None
    if cell.value:
        cell.data_type = "s"


def write_smb_ks_rt_report(template_path, output_path, meta, records):
    target = Path(output_path)
    if target.resolve() == Path(template_path).resolve():
        raise ValueError("성적서는 등록 양식과 다른 파일에 저장하세요.")
    if not records:
        raise ValueError("출력할 RT 검사 행이 없습니다.")
    book = load_workbook(template_path)
    try:
        if book.properties.keywords != KS_RT_LAYOUT or len(book.worksheets) != 2:
            raise ValueError("등록된 중소업체 KS RT 양식인지 확인하세요.")
        cover, continuation = book.worksheets
        if continuation["A8"].value != "Film Ident. No." or "Sketch" not in str(continuation["A35"].value):
            raise ValueError("KS RT 양식의 필름 판독 결과표 위치가 변경되었습니다.")
        for key, (address, _) in COVER_FIELDS.items():
            if meta.get(key):
                _set_text(cover, address, meta[key])
        pages = [continuation]
        capacity = 24
        for _ in range(capacity, len(records), capacity):
            pages.append(_copy_result_page(book, continuation, len(pages) + 2))
        total = len(pages) + 1
        _set_text(cover, "N3", f"Page 1 of {total}")
        for page_index, page in enumerate(pages):
            _set_text(page, "S2", f"Page {page_index + 2} of {total}")
            _set_text(page, "R3", meta.get("customer"))
            _set_text(page, "R5", meta.get("report_no"))
            for row, record in enumerate(records[page_index * capacity:(page_index + 1) * capacity], 11):
                joint = str(record.get("Joint") or record.get("Joint No.") or "").strip()
                if not joint:
                    raise ValueError(f"{page_index * capacity + row - 10}번째 RT 행의 필름 식별번호가 비어 있습니다.")
                result = str(record.get("Result") or record.get("결과") or "").strip().upper()
                accepted = result in ("ACC", "ACCEPT", "ACCEPTED", "PASS", "합격")
                rejected = result in ("REJ", "REJECT", "REJECTED", "FAIL", "불합격")
                remarks = record.get("Remarks") or record.get("Rem") or ""
                date = record.get("Date") or ""
                fields = {
                    "A": joint, "B": record.get("Loc") or record.get("Location"),
                    "C": "V" if accepted else None if rejected else record.get("Acc"),
                    "D": "V" if rejected else None if accepted else record.get("Rej"),
                    "E": record.get("Deg"), "V": record.get("Welder"),
                    "X": " / ".join(str(value) for value in (date, remarks) if value),
                }
                for col, value in fields.items():
                    _set_text(page, f"{col}{row}", value)
                for index in range(1, 16):
                    cell = page.cell(row, index + 5)
                    _set_text(page, cell.coordinate, record.get(f"D{index}"))
        book.properties.keywords = ""
        target.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=target.parent) as folder:
            staged = Path(folder, target.name)
            book.save(staged)
            restore_footer_graphics(template_path, staged, sheet_sources={1: 1, **{i: 2 for i in range(2, total + 1)}})
            os.replace(staged, target)
    finally:
        book.close()
    return str(target)
