"""Import and export Central contract estimate (산출내역서) Excel sheets.

Supports both:
1. Standard template exported directly from the app (``산출내역서_표준양식.xlsx``)
2. Real KDHC branch contract estimate spreadsheets with varying column headers

Parsed expected quantities map to ``central_reference_data.json`` and parsed
material/labor unit prices map to ``config.json`` (``MATERIAL_COST``,
``LABOR_COST``, ``CONTRACT_QTY``).
"""

from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
from copy import deepcopy
from pathlib import Path
from typing import Any, Mapping

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from site_apps.central.src.reference_data import (
    DEFAULT_EXPECTED_QUANTITIES,
    recalculate_expected_subtotals,
)
from site_apps.central.src.runtime_config import replace_runtime_file


# (billing_key, shift_label, ref_qty_key, display_method, display_spec, unit)
ESTIMATE_ITEM_SPECS: tuple[tuple[str, str, str, str, str, str], ...] = (
    ("PAUT_300A 이상", "일반", "PAUT_300A이상", "PAUT", "300A이상", "m"),
    ("PAUT_300A 이상", "야간", "PAUT_300A이상-야간", "PAUT", "300A이상-야간", "m"),
    ("PAUT_250A", "일반", "PAUT_250A", "PAUT", "250A", "m"),
    ("PAUT_250A", "야간", "PAUT_250A-야간", "PAUT", "250A-야간", "m"),
    ("PAUT_200A", "일반", "PAUT_200A", "PAUT", "200A", "m"),
    ("PAUT_200A", "야간", "PAUT_200A-야간", "PAUT", "200A-야간", "m"),
    ("PAUT_150A-125A", "일반", "PAUT_150A~125A", "PAUT", "150A~125A", "m"),
    ("PAUT_150A-125A", "야간", "PAUT_150A~125A-야간", "PAUT", "150A~125A-야간", "m"),
    ("PAUT_100A 이하", "일반", "PAUT_100A이하", "PAUT", "100A이하", "m"),
    ("PAUT_100A 이하", "야간", "PAUT_100A이하-야간", "PAUT", "100A이하-야간", "m"),
    ('RT_3 1/3 x 12"', "일반", "RT_150A~100A", "RT", "150A~100A (3 1/3 x 12\")", "매"),
    ('RT_3 1/3 x 12"', "야간", "RT_150A~100A-야간", "RT", "150A~100A-야간 (3 1/3 x 12\")", "매"),
    ('RT_3 1/3 x 6"', "일반", "RT_80A이하", "RT", "80A이하 (3 1/3 x 6\")", "매"),
    ('RT_3 1/3 x 6"', "야간", "RT_80A이하-야간", "RT", "80A이하-야간 (3 1/3 x 6\")", "매"),
    ("MT_MT", "일반", "MT_전체(주간)", "MT", "전체(주간)", "m"),
    ("MT_MT", "야간", "MT_전체(야간)", "MT", "전체(야간)", "m"),
    ("PT_PT", "일반", "PT_전체(주간)", "PT", "전체(주간)", "m"),
    ("PT_PT", "야간", "PT_전체(야간)", "PT", "전체(야간)", "m"),
)

_PAIR_TO_REF_KEY: dict[tuple[str, str], str] = {
    (bkey, shift): ref_key for bkey, shift, ref_key, *_ in ESTIMATE_ITEM_SPECS
}
_REF_KEY_TO_PAIR: dict[str, tuple[str, str]] = {
    ref_key: (bkey, shift) for bkey, shift, ref_key, *_ in ESTIMATE_ITEM_SPECS
}


def _to_number(value: object) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace(",", "").replace("원", "").strip()
    if not text or text == "-":
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _fmt_qty(value: float) -> str:
    if abs(value - round(value)) < 1e-9:
        return str(int(round(value)))
    return f"{value:.4f}".rstrip("0").rstrip(".")


def _compact(text: object) -> str:
    return re.sub(r"\s+", "", str(text or "")).upper()


def _identify_item(row_text: str, explicit_shift: str = "") -> tuple[str, str] | None:
    """Map a row description to (billing_key, shift_label) or None."""
    compact = _compact(row_text)
    if not compact:
        return None
    # Skip subtotal / grand-total rows
    if any(token in compact for token in ("소계", "합계", "총계", "TOTAL", "부가세", "제경비", "일반관리비", "이윤")):
        return None

    shift_src = _compact(explicit_shift) or compact
    shift = "야간" if ("야간" in shift_src or "NIGHT" in shift_src) else "일반"

    # Method detection
    if "PAUT" in compact or "위상배열" in compact:
        if "300" in compact:
            return ("PAUT_300A 이상", shift)
        if "250" in compact:
            return ("PAUT_250A", shift)
        if "200" in compact:
            return ("PAUT_200A", shift)
        if "150" in compact or "125" in compact:
            return ("PAUT_150A-125A", shift)
        if "100" in compact:
            return ("PAUT_100A 이하", shift)
        return None

    if "RT" in compact or "방사선" in compact:
        if "12\"" in compact or "12인치" in compact or "150" in compact or "100A" in compact or "X12" in compact or "×12" in compact:
            return ('RT_3 1/3 x 12"', shift)
        if "6\"" in compact or "6인치" in compact or "80A" in compact or "X6" in compact or "×6" in compact:
            return ('RT_3 1/3 x 6"', shift)
        return None

    if "MT" in compact or "자분" in compact:
        return ("MT_MT", shift)

    if "PT" in compact or "침투" in compact:
        return ("PT_PT", shift)

    return None


def _detect_columns(ws) -> tuple[int, dict[str, int]]:
    """Scan top rows to locate header row and relevant column indices (1-based)."""
    best_row = 0
    best_map: dict[str, int] = {}
    max_scan_row = min(ws.max_row, 25)
    max_scan_col = min(ws.max_column, 20)

    for r in range(1, max_scan_row + 1):
        col_map: dict[str, int] = {}
        for c in range(1, max_scan_col + 1):
            cell_text = _compact(ws.cell(r, c).value)
            # Also check merged 2-row headers (combine r and r+1)
            next_text = _compact(ws.cell(r + 1, c).value) if r < max_scan_row else ""
            combined = cell_text + next_text
            if not combined:
                continue

            if "항목" in cell_text or "품명" in cell_text or "방법" in cell_text or "공종" in cell_text:
                col_map.setdefault("method", c)
            if "규격" in cell_text:
                col_map.setdefault("spec", c)
            if "구분" in cell_text or "주야" in cell_text or "주간" in cell_text:
                col_map.setdefault("shift", c)
            if "예상량" in combined or "수량" in combined or "물량" in combined:
                if "금액" not in combined:
                    col_map.setdefault("qty", c)
            if "재료비" in combined and "금액" not in combined:
                col_map.setdefault("material", c)
            elif "재료" in cell_text and "단가" in next_text:
                col_map.setdefault("material", c)
            if ("노무비" in combined or "인건비" in combined) and "금액" not in combined:
                col_map.setdefault("labor", c)
            elif ("노무" in cell_text or "인건" in cell_text) and "단가" in next_text:
                col_map.setdefault("labor", c)

        score = len(col_map)
        if score > len(best_map) and "qty" in col_map:
            best_row = r
            best_map = col_map

    return best_row, best_map


def parse_contract_estimate_excel(file_path: os.PathLike[str] | str) -> dict[str, Any]:
    """Parse expected quantities and material/labor unit prices from an Excel file."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {path}")

    wb = openpyxl.load_workbook(str(path), data_only=True)
    try:
        best_result: dict[str, Any] | None = None
        for ws in wb.worksheets:
            header_row, col_map = _detect_columns(ws)
            if not header_row or "qty" not in col_map:
                continue

            expected_quantities: dict[str, str] = {}
            material_cost: dict[str, int] = {}
            labor_cost_day: dict[str, int] = {}
            labor_cost_night: dict[str, int] = {}
            matched_rows: list[dict[str, Any]] = []

            qty_col = col_map["qty"]
            mat_col = col_map.get("material")
            lab_col = col_map.get("labor")
            shift_col = col_map.get("shift")

            # Determine text columns (everything before qty_col, plus method/spec)
            text_cols = sorted(
                set(range(1, qty_col))
                | {c for k, c in col_map.items() if k in ("method", "spec", "shift")}
            )

            for r in range(header_row + 1, ws.max_row + 1):
                row_desc = " ".join(
                    str(ws.cell(r, c).value or "").strip()
                    for c in text_cols
                    if ws.cell(r, c).value is not None
                ).strip()
                if not row_desc:
                    continue

                explicit_shift = (
                    str(ws.cell(r, shift_col).value or "").strip()
                    if shift_col is not None
                    else ""
                )
                identified = _identify_item(row_desc, explicit_shift=explicit_shift)
                if identified is None:
                    continue

                bkey, shift = identified
                ref_key = _PAIR_TO_REF_KEY.get((bkey, shift))
                if not ref_key:
                    continue

                qty_val = _to_number(ws.cell(r, qty_col).value)
                mat_val = _to_number(ws.cell(r, mat_col).value) if mat_col else None
                lab_val = _to_number(ws.cell(r, lab_col).value) if lab_col else None

                if qty_val is None and mat_val is None and lab_val is None:
                    continue

                if qty_val is not None and qty_val >= 0:
                    expected_quantities[ref_key] = _fmt_qty(qty_val)
                if mat_val is not None and mat_val > 0:
                    mat_int = int(round(mat_val))
                    if shift == "야간":
                        material_cost.setdefault(bkey, mat_int)
                    else:
                        material_cost[bkey] = mat_int
                if lab_val is not None and lab_val > 0:
                    if shift == "야간":
                        labor_cost_night[bkey] = int(round(lab_val))
                    else:
                        labor_cost_day[bkey] = int(round(lab_val))

                matched_rows.append({
                    "row": r,
                    "ref_key": ref_key,
                    "billing_key": bkey,
                    "shift": shift,
                    "qty": expected_quantities.get(ref_key),
                    "material": int(round(mat_val)) if (mat_val is not None and mat_val > 0) else None,
                    "labor": int(round(lab_val)) if (lab_val is not None and lab_val > 0) else None,
                })

            if best_result is None or len(matched_rows) > len(best_result["matched_rows"]):
                best_result = {
                    "sheet_name": ws.title,
                    "expected_quantities": expected_quantities,
                    "material_cost": material_cost,
                    "labor_cost_day": labor_cost_day,
                    "labor_cost_night": labor_cost_night,
                    "matched_rows": matched_rows,
                }
    finally:
        wb.close()

    if best_result is None or not best_result["matched_rows"]:
        raise ValueError(
            "산출내역서에서 인식 가능한 항목(PAUT/RT/MT/PT)과 수량 열을 찾지 못했습니다.\n"
            "'표준 양식 내보내기'로 양식을 받아 입력 후 다시 시도해 주세요."
        )

    return best_result


def export_contract_estimate_template(
    output_path: os.PathLike[str] | str,
    *,
    expected_quantities: Mapping[str, object] | None = None,
    billing_config: Mapping[str, Any] | None = None,
) -> Path:
    """Export a clean standard contract-estimate Excel template pre-filled with current values."""
    exp = recalculate_expected_subtotals(expected_quantities or DEFAULT_EXPECTED_QUANTITIES)
    cfg = billing_config or {}
    mat_map = cfg.get("MATERIAL_COST", {})
    lab_pipe = cfg.get("LABOR_COST", {}).get("열배관", {})
    lab_day = lab_pipe.get("일반", {})
    lab_night = lab_pipe.get("야간", {})

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "산출내역서"

    headers = ["방법", "규격", "구분", "단위", "예상량", "재료비 단가", "노무비 단가"]
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True)
    body_font = Font(name="맑은 고딕", size=10)
    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    for row_idx, (bkey, shift, ref_key, method, spec, unit) in enumerate(ESTIMATE_ITEM_SPECS, start=2):
        qty_str = exp.get(ref_key, "")
        qty_num = _to_number(qty_str)
        mat_num = mat_map.get(bkey, "")
        lab_num = (lab_night if shift == "야간" else lab_day).get(bkey, "")

        values = [
            method,
            spec,
            "야간" if shift == "야간" else "주간",
            unit,
            int(qty_num) if (qty_num is not None and abs(qty_num - round(qty_num)) < 1e-9) else qty_num,
            mat_num,
            lab_num,
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = body_font
            cell.border = border
            if col_idx <= 4:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if isinstance(val, (int, float)):
                    cell.number_format = "#,##0" if col_idx >= 6 else "#,##0.####"
        ws.row_dimensions[row_idx].height = 20

    col_widths = (10, 28, 10, 8, 12, 16, 16)
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width

    target = Path(output_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(target))
    wb.close()
    return target


def apply_billing_config_update(
    config_path: os.PathLike[str] | str,
    parsed: Mapping[str, Any],
) -> dict[str, Any]:
    """Atomically update MATERIAL_COST, LABOR_COST, and CONTRACT_QTY in config.json."""
    target = Path(config_path).resolve()
    existing: dict[str, Any] = {}
    if target.exists():
        try:
            with target.open("r", encoding="utf-8") as stream:
                loaded = json.load(stream)
            if isinstance(loaded, dict):
                existing = deepcopy(loaded)
        except (OSError, json.JSONDecodeError, UnicodeError):
            existing = {}

    mat_cost = existing.setdefault("MATERIAL_COST", {})
    for bkey, val in (parsed.get("material_cost") or {}).items():
        mat_cost[bkey] = int(val)

    labor_pipe = existing.setdefault("LABOR_COST", {}).setdefault("열배관", {})
    labor_day = labor_pipe.setdefault("일반", {})
    labor_night = labor_pipe.setdefault("야간", {})
    for bkey, val in (parsed.get("labor_cost_day") or {}).items():
        labor_day[bkey] = int(val)
    for bkey, val in (parsed.get("labor_cost_night") or {}).items():
        labor_night[bkey] = int(val)

    qty_pipe = existing.setdefault("CONTRACT_QTY", {}).setdefault("열배관", {})
    qty_day = qty_pipe.setdefault("일반", {})
    qty_night = qty_pipe.setdefault("야간", {})
    for ref_key, val_str in (parsed.get("expected_quantities") or {}).items():
        pair = _REF_KEY_TO_PAIR.get(ref_key)
        num = _to_number(val_str)
        if pair is None or num is None:
            continue
        bkey, shift = pair
        clean_num = int(round(num)) if abs(num - round(num)) < 1e-9 else num
        if shift == "야간":
            qty_night[bkey] = clean_num
        else:
            qty_day[bkey] = clean_num

    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        backup = target.with_name(f"{target.name}.bak")
        backup_tmp = backup.with_name(f".{backup.name}.tmp")
        shutil.copy2(target, backup_tmp)
        replace_runtime_file(backup_tmp, backup)

    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            "w",
            encoding="utf-8",
            dir=target.parent,
            prefix=f".{target.name}.",
            suffix=".tmp",
            delete=False,
        ) as stream:
            temp_path = Path(stream.name)
            json.dump(existing, stream, ensure_ascii=False, indent=4)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        replace_runtime_file(temp_path, target)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)

    return existing
