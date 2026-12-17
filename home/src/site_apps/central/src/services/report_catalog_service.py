"""Read-only historical NDT report archive scanner & per-profile catalog store.

Scans organized archive folders (e.g. ``N:\\개인\\1.5 2025 성적서`` containing
corporation folders such as ``서울검사`` / ``인스펙트``, client subfolders,
``*발행대장*.xls(x)`` ledgers, and issued reports) without ever modifying source
files. Stores extracted client/item/material/standard/report-prefix metadata
atomically inside ``profiles/<profile_id>/data/report_catalog.json``.

Signature scan folders (e.g. ``서명 스캔본 사용금지``) are explicitly skipped.
"""
from __future__ import annotations

from collections import Counter
from collections.abc import Iterator
from datetime import datetime
import json
import os
from pathlib import Path
import re
from typing import Any, Callable

import openpyxl

from site_apps.central.src.services.client_contract_store import (
    load_client_contract_store,
    upsert_client,
)
from site_apps.central.src.site_profile import (
    SiteProfile,
    get_active_profile,
    get_profile_data_dir,
)

CATALOG_FILENAME = "report_catalog.json"
EXCEL_EXTS = {".xlsx", ".xlsm", ".xls"}
CORP_FOLDER_HINTS = ("서울검사", "인스펙트")
SKIP_FOLDER_KEYWORDS = ("서명", "스캔", "사용금지", "휴지통", "__pycache__")
TEMPLATE_FOLDER_KEYWORDS = ("성적서 양식", "양식")
KNOWN_METHODS = ("PAUT", "PMI", "MT", "PT", "RT", "UT", "VT")
KNOWN_STANDARDS = ("ASME", "ASTM", "JIS", "KS", "ISO", "AWS", "API", "EN")

try:
    import xlrd as _xlrd  # type: ignore
except ImportError:
    _xlrd = None


def has_xls_support() -> bool:
    """Return True if legacy .xls reading via xlrd is available."""
    return _xlrd is not None


def get_report_catalog_path(profile: SiteProfile | None = None) -> str:
    active = profile or get_active_profile()
    profile_dir = get_profile_data_dir(active)
    if profile_dir:
        return os.path.join(profile_dir, CATALOG_FILENAME)
    base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "data"))
    os.makedirs(base_dir, exist_ok=True)
    return os.path.join(base_dir, CATALOG_FILENAME)


def _empty_catalog() -> dict[str, Any]:
    return {
        "version": 1,
        "source_roots": [],
        "scanned_at": "",
        "xls_supported": has_xls_support(),
        "templates": [],
        "clients": [],
        "items": [],
        "stats": {
            "client_count": 0,
            "ledger_count": 0,
            "item_count": 0,
            "skipped_xls_count": 0,
        },
    }


def load_report_catalog(profile: SiteProfile | None = None) -> dict[str, Any]:
    path = get_report_catalog_path(profile)
    if not os.path.isfile(path):
        return _empty_catalog()
    try:
        with open(path, "r", encoding="utf-8") as stream:
            data = json.load(stream)
        if not isinstance(data, dict):
            return _empty_catalog()
        base = _empty_catalog()
        base.update(data)
        for item in base.get("items") or []:
            if isinstance(item, dict) and _is_customer_label(item.get("customer")):
                item["customer"] = ""
        return base
    except (OSError, ValueError, TypeError):
        return _empty_catalog()


def save_report_catalog(catalog: dict[str, Any], profile: SiteProfile | None = None) -> str:
    path = get_report_catalog_path(profile)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    tmp_path = path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as stream:
        json.dump(catalog, stream, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)
    return path


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if text.lower() in ("nan", "none", "null"):
        return ""
    text = re.sub(r"\s+", " ", text)
    return text


def _normalize_date_text(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    text = _clean_text(value)
    if not text:
        return ""
    m = re.search(r"(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})", text)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return text[:10]


def _extract_method_from_text(text: str) -> str:
    upper = str(text or "").upper()
    for method in KNOWN_METHODS:
        if re.search(rf"(?<![A-Z]){method}(?![A-Z])", upper):
            return method
    return ""


def _extract_standard_from_text(text: str) -> str:
    upper = str(text or "").upper()
    for std in KNOWN_STANDARDS:
        if re.search(rf"(?<![A-Z]){std}(?![A-Z])", upper):
            return std
    return ""


def _extract_report_prefix(report_no: str) -> str:
    """Extract stable prefix before trailing sequence numbers (e.g. 'SIS/GI-JST-MT-')."""
    text = _clean_text(report_no)
    if not text:
        return ""
    m = re.match(r"^([A-Za-z0-9/_\-\s]+?-(?:PAUT|PMI|MT|PT|RT|UT|VT)-)", text, re.I)
    if m:
        return re.sub(r"\s+", "", m.group(1))
    m2 = re.match(r"^(.+?)\d+(?:\s*[~_\-]\s*\d+)?(?:\([^)]*\))?$", text)
    if m2:
        return m2.group(1).strip()
    return text


_PROJECT_ONLY_KEYWORDS = (
    "사업장", "NDT 검사", "NDT검사", "비파괴검사", "정기검사", "정밀검사",
    "PJT", "PROJECT", "공사", "현장", "신축", "증설", "보수",
)


def _looks_like_project_title(text: str) -> bool:
    upper = str(text or "").upper()
    return any(kw.upper() in upper for kw in _PROJECT_ONLY_KEYWORDS)


def _extract_size_hint(text: str) -> str:
    """Extract dimensional/size token such as Ø120, 100A, M24, 25T, 50x100 from text."""
    s = _clean_text(text)
    if not s:
        return ""
    patterns = (
        r"[ØΦφ]\s*\d+(?:\.\d+)?(?:\s*[xX×*]\s*\d+(?:\.\d+)?)*(?:\s*(?:mm|L\b))?",
        r"\b\d+(?:\.\d+)?\s*[xX×*]\s*\d+(?:\.\d+)?(?:\s*[xX×*]\s*\d+(?:\.\d+)?)?(?:\s*mm)?\b",
        r"\b\d+(?:\.\d+)?\s*(?:A|T|NB|INCH|IN)\b(?!\s*/\s*[A-Za-z])",
        r"\bM\d{1,3}(?:\s*[xX×]\s*\d+(?:\.\d+)?)?\b",
    )
    for pat in patterns:
        m = re.search(pat, s, re.I)
        if m:
            return re.sub(r"\s+", "", m.group(0))
    return ""


def _split_project_and_item(combined: str) -> tuple[str, str]:
    text = _clean_text(combined)
    if not text:
        return "", ""
    if "/" in text:
        parts = [p.strip() for p in text.split("/", 1)]
        proj = "" if parts[0].upper() == "N/A" else parts[0]
        item = "" if parts[1].upper() == "N/A" else parts[1]
        return proj, item
    if _looks_like_project_title(text):
        return text, ""
    return "", text


def _iter_sheet_rows(file_path: Path, max_rows: int = 500, max_cols: int = 18) -> list[list[Any]]:
    sheets = _iter_workbook_rows(file_path, max_rows, max_cols)
    try:
        return next(sheets, [])
    finally:
        sheets.close()


def _iter_workbook_rows(
    file_path: Path, max_rows: int | None = None, max_cols: int | None = None,
) -> Iterator[list[list[Any]]]:
    """Read-only row reader supporting .xlsx/.xlsm via openpyxl and .xls via xlrd."""
    ext = file_path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        try:
            for ws in wb.worksheets:
                yield [list(row) for row in ws.iter_rows(max_row=max_rows, max_col=max_cols, values_only=True)]
        finally:
            wb.close()

    if ext == ".xls":
        if _xlrd is None:
            raise RuntimeError("xlrd_missing")
        wb = _xlrd.open_workbook(str(file_path))
        try:
            for sh in wb.sheets():
                rows = []
                row_count = sh.nrows if max_rows is None else min(sh.nrows, max_rows)
                col_count = sh.ncols if max_cols is None else min(sh.ncols, max_cols)
                for r in range(row_count):
                    row_vals = []
                    for c in range(col_count):
                        cell = sh.cell(r, c)
                        value = cell.value
                        if cell.ctype == _xlrd.XL_CELL_DATE:
                            try:
                                value = _xlrd.xldate_as_datetime(value, wb.datemode)
                            except (ValueError, OverflowError):
                                pass
                        row_vals.append(value)
                    rows.append(row_vals)
                yield rows
        finally:
            wb.release_resources()


def parse_ledger_file(file_path: Path, *, corp_name: str, client_name: str) -> list[dict[str, Any]]:
    """Parse a per-client '성적서 발행대장' Excel workbook (read-only)."""
    raw_rows = _iter_sheet_rows(file_path, max_rows=2000, max_cols=16)
    if not raw_rows:
        return []

    header_idx = -1
    col_map: dict[str, int] = {}
    for idx, row in enumerate(raw_rows[:12]):
        joined = [re.sub(r"\s+", "", _clean_text(v)) for v in row]
        if any("발행번호" in c or "보고서번호" in c for c in joined) and any(
            "발주처" in c or "품명" in c or "발행일자" in c for c in joined
        ):
            header_idx = idx
            for c_idx, label in enumerate(joined):
                if "발행일자" in label or "검사일자" in label:
                    col_map.setdefault("date", c_idx)
                elif "발행번호" in label or "보고서번호" in label:
                    col_map.setdefault("report_no", c_idx)
                elif "발주처" in label or "고객" in label:
                    col_map.setdefault("customer", c_idx)
                elif "품명" in label or "공사명" in label:
                    col_map.setdefault("project_item", c_idx)
                elif "의뢰자" in label or "담당" in label:
                    col_map.setdefault("requester", c_idx)
                elif "발급자" in label or "검사자" in label:
                    col_map.setdefault("issuer", c_idx)
                elif "비고" in label or "규격" in label:
                    col_map.setdefault("remark", c_idx)
            break

    if header_idx < 0:
        return []

    entries: list[dict[str, Any]] = []
    for row in raw_rows[header_idx + 1 :]:
        def cell_at(key: str) -> Any:
            pos = col_map.get(key)
            if pos is None or pos >= len(row):
                return ""
            return row[pos]

        report_no = _clean_text(cell_at("report_no"))
        project_item = _clean_text(cell_at("project_item"))
        customer = _clean_text(cell_at("customer"))
        if not report_no and not project_item:
            continue

        issue_date = _normalize_date_text(cell_at("date"))
        requester = _clean_text(cell_at("requester"))
        issuer = _clean_text(cell_at("issuer"))
        remark = _clean_text(cell_at("remark"))
        project_name, item_name = _split_project_and_item(project_item)
        method = _extract_method_from_text(report_no) or _extract_method_from_text(file_path.name)
        standard = _extract_standard_from_text(remark) or _extract_standard_from_text(report_no)

        entries.append(
            {
                "corp": corp_name,
                "client": client_name,
                "issue_date": issue_date,
                "report_no": report_no,
                "report_prefix": _extract_report_prefix(report_no),
                "customer": customer,
                "project_name": project_name,
                "item_name": item_name,
                "size": _extract_size_hint(item_name),
                "material": "",
                "thickness": "",
                "method": method,
                "standard": standard,
                "requester": requester,
                "issuer": issuer,
                "from_report": False,
                "source_file": str(file_path),
            }
        )
    return entries


def parse_report_cover(file_path: Path, *, corp_name: str, client_name: str) -> dict[str, Any] | None:
    """Read each worksheet and supplement the first report with related sheet values."""
    report = None
    other_report = False
    candidates: dict[str, set[str]] = {field: set() for field in ("customer", "material", "size", "thickness")}
    for rows in _iter_workbook_rows(file_path):
        sheet = _parse_report_sheet(rows, file_path, corp_name=corp_name, client_name=client_name)
        if sheet is None:
            if report is not None and not other_report and (customer := _customer_from_report_rows(rows)):
                candidates["customer"].add(customer)
            continue
        if report is None:
            report = sheet
            continue
        identity_fields = ("report_no", "project_name", "item_name")
        if any(report[key] and sheet[key] and report[key] != sheet[key] for key in identity_fields):
            if sheet["report_no"] or sheet["item_name"]:
                other_report = True
            continue
        if other_report:
            if not (sheet["report_no"] and sheet["report_no"] == report["report_no"]):
                continue
            other_report = False
        for field, values in candidates.items():
            value = sheet[field]
            if value and value.upper() not in ("N/A", "NA"):
                values.add(value)

    if report is not None:
        for field, values in candidates.items():
            if report[field].upper() in ("", "N/A", "NA") and len(values) == 1:
                report[field] = next(iter(values))
    return report


def _should_fill_report_field(field: str, current: Any, incoming: Any) -> bool:
    if not incoming:
        return False
    if not current:
        return True
    return (
        field in ("material", "size", "thickness")
        and str(current).strip().upper() in ("N/A", "NA")
        and str(incoming).strip().upper() not in ("N/A", "NA")
    )


def _is_customer_label(value: Any) -> bool:
    return re.sub(r"[\s:/：]+", "", str(value or "")).casefold() in {
        "발주처", "customer", "customer발주처", "발주처customer",
    }


def _customer_from_report_rows(rows) -> str:
    """Read the customer value from the bilingual heading shared by cover and continuation sheets."""
    def valid(value):
        text = _clean_text(value)
        compact = re.sub(r"\s+", "", text).casefold()
        if not compact or compact in ("n/a", "na", "-", "/") or _is_customer_label(text):
            return ""
        if re.search(r"report\s*(?:no|number)|보고서\s*번호|성적서\s*번호", text, re.I):
            return ""
        return text

    for index, row in enumerate(rows[:10]):
        for col, value in enumerate(row):
            label = _clean_text(value)
            inline = re.fullmatch(r"(?:Customer|발\s*주\s*처)\s*[:：]\s*(.+)", label, re.I)
            if inline and (name := valid(inline.group(1))):
                return name
            if not _is_customer_label(label):
                continue
            for cell in row[col + 1:col + 9]:
                if _is_customer_label(cell):
                    break
                if name := valid(cell):
                    return name
            if index + 1 < len(rows) and col < len(rows[index + 1]):
                if name := valid(rows[index + 1][col]):
                    return name
    return ""


def _remember_item_specs(target: dict[str, Any], source: dict[str, Any]) -> None:
    """Keep the material and size pairs observed together in an original report."""
    if not source.get("from_report"):
        return
    pairs = [list(pair) for pair in target.get("item_specs", [])]
    incoming = source.get("item_specs") or [[source.get("material", ""), source.get("size", "")]]
    for pair in incoming:
        if any(pair) and list(pair) not in pairs:
            pairs.append(list(pair))
    if pairs:
        target["item_specs"] = pairs


def _catalog_report_entries(path: Path, *, corp_name: str, client_name: str) -> list[dict[str, Any]]:
    if _extract_method_from_text(path.name) == "UT":
        from site_apps.central.src.services.ut_report_service import read_ut_reports, ut_result_grid_rows

        reports = read_ut_reports(path)
        if reports:
            entries = []
            for report in reports:
                cover = report["cover"]
                detail = _clean_text(cover.get("적용규격 / 절차서 / 개정"))
                number = _clean_text(cover.get("보고서 번호"))
                grid = ut_result_grid_rows(report)
                entries.append({
                    "corp": corp_name, "client": client_name, "from_report": True, "method": "UT",
                    "item_name": _clean_text(cover.get("품명")), "project_name": _clean_text(cover.get("공사명")),
                    "customer": _clean_text(cover.get("발주처")), "dwg_no": _clean_text(cover.get("도면/제작번호")),
                    "material": _clean_text(cover.get("재질")), "thickness": _clean_text(cover.get("두께")),
                    "standard": _extract_standard_from_text(detail), "code_detail": detail,
                    "report_no": number, "report_prefix": _extract_report_prefix(number),
                    "ident_nos": [row["Joint No."] for row in grid], "result_count": len(grid),
                    "item_specs": [[row["재질"], row["관경"]] for row in grid if row["재질"] or row["관경"]],
                })
            return entries
    cover = parse_report_cover(path, corp_name=corp_name, client_name=client_name)
    return [cover] if cover else []


def _parse_report_sheet(raw_rows, file_path: Path, *, corp_name: str, client_name: str) -> dict[str, Any] | None:
    if not raw_rows:
        return None

    _LABEL_STOPWORDS = (
        "공사명", "품명", "재질", "두께", "발주처", "번호", "표면", "용접방법", "개선형태",
        "규격", "절차서", "탐상기", "크기", "사이즈", "Project", "Item Name", "Material", "Thickness",
        "Customer", "Surface", "Welding", "Groove", "Code", "Procedure", "Report No",
    )

    def _is_valid_value(val: str, *, allow_na: bool) -> bool:
        if not val or _is_customer_label(val):
            return False
        upper = val.upper().strip()
        if upper in ("N/A", "NA"):
            return allow_na
        if re.fullmatch(r"(?:SR|SERIAL)\.?\s*NO\.?", upper):
            return False
        if upper in ("-", "/", "MM", "℃", "℉", "REV.", "REV"):
            return False
        if any(sw in val for sw in _LABEL_STOPWORDS):
            return False
        return True

    def neighbor_value(r_idx: int, c_idx: int, *, allow_na: bool = False) -> str:
        row = raw_rows[r_idx]
        # Prefer cell directly below for vertical header/value forms (common in MT/PT/UT templates)
        if r_idx + 1 < len(raw_rows):
            below = raw_rows[r_idx + 1]
            for dc in (0, 1):
                if c_idx + dc < len(below):
                    val = _clean_text(below[c_idx + dc])
                    if _is_valid_value(val, allow_na=allow_na):
                        return val
        row = raw_rows[r_idx]
        for dc in range(1, 5):
            if c_idx + dc < len(row):
                val = _clean_text(row[c_idx + dc])
                if _is_valid_value(val, allow_na=allow_na):
                    return val
        return ""

    info: dict[str, Any] = {
        "corp": corp_name,
        "client": client_name,
        "issue_date": "",
        "report_no": "",
        "report_prefix": "",
        "customer": _customer_from_report_rows(raw_rows),
        "project_name": "",
        "item_name": "",
        "dwg_no": "",
        "size": "",
        "material": "",
        "thickness": "",
        "method": _extract_method_from_text(file_path.name),
        "standard": _extract_standard_from_text(file_path.name),
        "code_detail": "",
        "ident_nos": [],
        "interpretation": "",
        "result_count": 0,
        "requester": "",
        "issuer": "",
        "from_report": True,
        "source_file": str(file_path),
    }

    # 1) Cover metadata (rows 1..26)
    for r_idx, row in enumerate(raw_rows):
        for c_idx, raw_val in enumerate(row):
            label = _clean_text(raw_val)
            if not label:
                continue
            labeled_value = re.fullmatch(
                r"(재질|Material|두께|Thickness|사이즈|치수|관경|Size|Dimensions?)\s*[:：]\s*(.+)",
                label,
                re.I,
            )
            if labeled_value:
                name, value = labeled_value.groups()
                if name.lower() in ("재질", "material"):
                    field = "material"
                elif name.lower() in ("두께", "thickness"):
                    field = "thickness"
                else:
                    field = "size"
                if _is_valid_value(value, allow_na=field != "size") and (field != "size" or re.search(r"\d", value)):
                    if _should_fill_report_field(field, info[field], value):
                        info[field] = value
                continue
            compact = re.sub(r"\s+", "", label)
            if r_idx >= 26 and not re.fullmatch(
                r"(?:재질|Material|Material재질|재질Material|두께|Thickness|Thickness두께|두께Thickness|"
                r"치수|사이즈|관경|Size|Dimensions?)(?:[:：])?",
                compact,
                re.I,
            ):
                continue
            if ("공사명" in compact or "ProjectName" in compact) and not info["project_name"]:
                info["project_name"] = neighbor_value(r_idx, c_idx)
            elif ("품명" in compact or "ItemName" in compact) and not info["item_name"]:
                info["item_name"] = neighbor_value(r_idx, c_idx)
            elif ("도면" in compact or "Mfg.No" in compact or "Dwg." in compact) and not info["dwg_no"]:
                info["dwg_no"] = neighbor_value(r_idx, c_idx, allow_na=True)
            elif ("재질" in compact or "Material" in compact) and "Identification" not in compact and not info["material"]:
                info["material"] = neighbor_value(r_idx, c_idx, allow_na=True)
            elif ("두께" in compact or "Thickness" in compact) and not info["thickness"]:
                info["thickness"] = neighbor_value(r_idx, c_idx, allow_na=True)
            elif re.fullmatch(r"(?:Size|Dimensions?|사이즈|치수|관경|Size(?:사이즈|치수|관경)|(?:사이즈|치수|관경)Size)[:：]?", compact, re.I) and not info["size"]:
                size = neighbor_value(r_idx, c_idx)
                if re.search(r"\d", size):
                    info["size"] = size
            elif ("보고서번호" in compact or "ReportNo" in compact) and not info["report_no"]:
                info["report_no"] = neighbor_value(r_idx, c_idx)
            elif ("규격" in compact or "Code" in compact or "Procedure" in compact) and not info["code_detail"]:
                code_val = neighbor_value(r_idx, c_idx)
                if code_val:
                    if not re.search(r"\bRev\.?\s*\d", code_val, re.I) and r_idx + 1 < len(raw_rows):
                        for rev_col in range(c_idx + 1, len(row)):
                            if not re.fullmatch(r"Rev\.?|Revision|개정번호", _clean_text(row[rev_col]), re.I):
                                continue
                            next_row = raw_rows[r_idx + 1]
                            revision = _clean_text(next_row[rev_col]) if rev_col < len(next_row) else ""
                            if re.fullmatch(r"\d+[A-Za-z]?", revision):
                                code_val = f"{code_val} (Rev. {revision})"
                            break
                    info["code_detail"] = code_val
                    std = _extract_standard_from_text(code_val)
                    if std:
                        info["standard"] = std

    # 2) Result table body (Identification No. / 확인번호 ~ Interpretation / 판정)
    id_col = None
    interp_col = None
    remarks_col = None
    table_start = None
    for r_idx, row in enumerate(raw_rows):
        compacts = [re.sub(r"\s+", "", _clean_text(v)) for v in row]
        if any("IdentificationNo" in c or "확인번호" in c for c in compacts):
            for c_idx, c in enumerate(compacts):
                if id_col is None and ("IdentificationNo" in c or "확인번호" in c):
                    id_col = c_idx
                if interp_col is None and ("Interpretation" in c or c == "판정" or "Remarks" in c or c == "비고"):
                    interp_col = c_idx
                if "Remarks" in c or c == "비고":
                    remarks_col = c_idx
            table_start = r_idx + 1
            break

    if table_start is not None and id_col is not None:
        ident_list: list[str] = []
        interp_counter: Counter = Counter()
        remarks_sizes: set[str] = set()
        for row in raw_rows[table_start:]:
            joined_line = " ".join(_clean_text(v) for v in row if _clean_text(v))
            if not joined_line:
                continue
            if any(stop in joined_line for stop in ("여  백", "여백", "Sketch", "Examined by", "검사자", "Approved")):
                break
            id_val = _clean_text(row[id_col]) if id_col < len(row) else ""
            if not id_val or "확인번호" in re.sub(r"\s+", "", id_val) or "Identification" in id_val:
                continue
            if id_val not in ident_list:
                ident_list.append(id_val)
            if remarks_col is not None and remarks_col < len(row):
                size = _extract_size_hint(_clean_text(row[remarks_col]))
                if size:
                    remarks_sizes.add(size)
            if interp_col is not None and interp_col < len(row):
                interp_val = _clean_text(row[interp_col])
                if interp_val and interp_val not in ("판정", "비고", "Interpretation", "Remarks"):
                    interp_counter[interp_val] += 1
        info["ident_nos"] = ident_list[:15]
        info["result_count"] = len(ident_list)
        if interp_counter:
            info["interpretation"] = interp_counter.most_common(1)[0][0]
        if not info["size"] and len(remarks_sizes) == 1:
            info["size"] = next(iter(remarks_sizes))

    if not info["size"]:
        for candidate in [info["item_name"], *info["ident_nos"][:3]]:
            hint = _extract_size_hint(candidate)
            if hint:
                info["size"] = hint
                break

    if info["report_no"]:
        info["report_prefix"] = _extract_report_prefix(info["report_no"])
        if not info["method"]:
            info["method"] = _extract_method_from_text(info["report_no"])

    if not any((info["item_name"], info["material"], info["size"], info["thickness"], info["project_name"], info["report_no"], info["ident_nos"])):
        return None
    return info


def scan_report_archive(
    root_dir: str,
    *,
    max_reports_per_client: int = 100,
    progress_cb: Callable[[str], None] | None = None,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """Scan an NDT report archive folder (read-only) and return structured catalog data."""
    root = Path(root_dir)
    if not root.is_dir():
        raise FileNotFoundError(f"폴더를 찾을 수 없습니다: {root_dir}")

    templates: list[dict[str, str]] = []
    client_buckets: dict[tuple[str, str], dict[str, Any]] = {}
    item_buckets: dict[tuple[str, str, str, str, str], dict[str, Any]] = {}
    ledger_count = 0
    skipped_xls_count = 0

    def ensure_client(corp: str, client: str) -> dict[str, Any]:
        key = (corp, client)
        if key not in client_buckets:
            client_buckets[key] = {
                "corp": corp,
                "name": client,
                "customers": Counter(),
                "requesters": Counter(),
                "methods": Counter(),
                "standards": Counter(),
                "prefixes": Counter(),
                "latest_date": "",
                "latest_report_no": "",
                "entry_count": 0,
            }
        return client_buckets[key]

    def record_entry(entry: dict[str, Any]) -> None:
        corp = entry.get("corp", "")
        client = entry.get("client", "")
        cb = ensure_client(corp, client)
        cb["entry_count"] += 1
        if entry.get("customer"):
            cb["customers"][entry["customer"]] += 1
        if entry.get("requester"):
            cb["requesters"][entry["requester"]] += 1
        if entry.get("method"):
            cb["methods"][entry["method"]] += 1
        if entry.get("standard"):
            cb["standards"][entry["standard"]] += 1
        if entry.get("report_prefix"):
            cb["prefixes"][entry["report_prefix"]] += 1
        dt = entry.get("issue_date", "")
        if dt and dt >= cb["latest_date"]:
            cb["latest_date"] = dt
            if entry.get("report_no"):
                cb["latest_report_no"] = entry["report_no"]

        item_name = entry.get("item_name", "").strip()
        if not item_name:
            return
        ikey = (
            corp,
            client,
            item_name,
            entry.get("method", ""),
            entry.get("standard", ""),
        )
        existing = item_buckets.get(ikey)
        if existing is None:
            item_buckets[ikey] = {
                "corp": corp,
                "client": client,
                "customer": entry.get("customer", ""),
                "project_name": entry.get("project_name", ""),
                "item_name": item_name,
                "dwg_no": entry.get("dwg_no", ""),
                "size": entry.get("size", ""),
                "material": entry.get("material", ""),
                "thickness": entry.get("thickness", ""),
                "method": entry.get("method", ""),
                "standard": entry.get("standard", ""),
                "code_detail": entry.get("code_detail", ""),
                "ident_nos": list(entry.get("ident_nos") or [])[:15],
                "interpretation": entry.get("interpretation", ""),
                "result_count": int(entry.get("result_count") or 0),
                "from_report": bool(entry.get("from_report", False)),
                "report_prefix": entry.get("report_prefix", ""),
                "latest_date": dt,
                "latest_report_no": entry.get("report_no", ""),
                "latest_report_path": entry.get("source_file", "") if entry.get("from_report") else "",
                "count": 1,
            }
        else:
            existing["count"] += 1
            if entry.get("from_report"):
                existing["from_report"] = True
            for field in ("size", "material", "thickness", "customer", "project_name", "dwg_no", "code_detail", "interpretation", "report_prefix"):
                if entry.get(field) and (
                    not existing.get(field)
                    or (entry.get("from_report") and _should_fill_report_field(field, existing.get(field), entry[field]))
                ):
                    existing[field] = entry[field]
            for ident in entry.get("ident_nos") or []:
                if ident not in existing["ident_nos"] and len(existing["ident_nos"]) < 15:
                    existing["ident_nos"].append(ident)
            if int(entry.get("result_count") or 0) > existing.get("result_count", 0):
                existing["result_count"] = int(entry["result_count"])
            if dt and dt >= existing["latest_date"]:
                existing["latest_date"] = dt
                if entry.get("report_no"):
                    existing["latest_report_no"] = entry["report_no"]
                    existing["latest_report_path"] = entry.get("source_file", "") if entry.get("from_report") else ""
        _remember_item_specs(item_buckets[ikey], entry)

    # Detect top-level structure: corp folders (서울검사/인스펙트) vs flat client folders
    top_dirs = [d for d in sorted(root.iterdir()) if d.is_dir()]
    corp_pairs: list[tuple[str, Path]] = []
    for d in top_dirs:
        name = d.name
        if any(k in name for k in SKIP_FOLDER_KEYWORDS):
            continue
        if any(k in name for k in TEMPLATE_FOLDER_KEYWORDS):
            for tf in sorted(d.iterdir()):
                if tf.is_file() and tf.suffix.lower() in EXCEL_EXTS:
                    templates.append(
                        {
                            "name": tf.name,
                            "mode": _extract_method_from_text(tf.name) or "ETC",
                            "path": str(tf),
                        }
                    )
            continue
        if any(hint in name for hint in CORP_FOLDER_HINTS):
            corp_pairs.append((name, d))

    if not corp_pairs:
        # Treat root itself as a single group of client subfolders
        corp_pairs.append(("", root))

    for corp_name, corp_dir in corp_pairs:
        if cancel_event is not None and cancel_event.is_set():
            break
        for client_dir in sorted(corp_dir.iterdir()):
            if cancel_event is not None and cancel_event.is_set():
                break
            if not client_dir.is_dir():
                continue
            if any(k in client_dir.name for k in SKIP_FOLDER_KEYWORDS):
                continue
            client_name = client_dir.name.strip()
            ensure_client(corp_name, client_name)
            if progress_cb:
                progress_cb(f"{corp_name}/{client_name}" if corp_name else client_name)

            # 1) Parse top-level 발행대장 files first (fast & comprehensive)
            for f in sorted(client_dir.iterdir()):
                if cancel_event is not None and cancel_event.is_set():
                    break
                if not f.is_file():
                    continue
                if "발행대장" in f.name and f.suffix.lower() in EXCEL_EXTS:
                    try:
                        rows = parse_ledger_file(f, corp_name=corp_name, client_name=client_name)
                        ledger_count += 1
                        for entry in rows:
                            record_entry(entry)
                    except RuntimeError as exc:
                        if str(exc) == "xlrd_missing":
                            skipped_xls_count += 1
                    except Exception:
                        continue

            # 2) Sample up to max_reports_per_client issued Excel reports via os.walk with early exit
            #    (avoids enumerating thousands of PDFs on cloud-mounted drives like MYBOX N:\)
            if max_reports_per_client > 0:
                sampled = 0
                stop_client = False
                for dirpath, dirnames, filenames in os.walk(client_dir):
                    if stop_client or (cancel_event is not None and cancel_event.is_set()):
                        break
                    dirnames[:] = sorted(d for d in dirnames if not any(k in d for k in SKIP_FOLDER_KEYWORDS))
                    for fname in sorted(filenames):
                        if sampled >= max_reports_per_client or (cancel_event is not None and cancel_event.is_set()):
                            stop_client = True
                            break
                        if "발행대장" in fname or fname.startswith("~$"):
                            continue
                        ext = os.path.splitext(fname)[1].lower()
                        if ext not in EXCEL_EXTS:
                            continue
                        fpath = Path(dirpath) / fname
                        try:
                            entries = _catalog_report_entries(fpath, corp_name=corp_name, client_name=client_name)
                            if entries:
                                for entry in entries:
                                    record_entry(entry)
                                sampled += 1
                                if progress_cb and sampled % 10 == 0:
                                    progress_cb(f"{corp_name}/{client_name} ({sampled}건 추출)" if corp_name else f"{client_name} ({sampled}건 추출)")
                        except RuntimeError as exc:
                            if str(exc) == "xlrd_missing":
                                skipped_xls_count += 1
                                stop_client = True
                                break
                        except Exception:
                            continue

    clients_out: list[dict[str, Any]] = []
    for (_corp, _name), cb in sorted(client_buckets.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        clients_out.append(
            {
                "corp": cb["corp"],
                "name": cb["name"],
                "top_customers": [k for k, _ in cb["customers"].most_common(5)],
                "requesters": [k for k, _ in cb["requesters"].most_common(5)],
                "methods": [k for k, _ in cb["methods"].most_common(6)],
                "standards": [k for k, _ in cb["standards"].most_common(5)],
                "report_prefixes": [k for k, _ in cb["prefixes"].most_common(5)],
                "latest_date": cb["latest_date"],
                "latest_report_no": cb["latest_report_no"],
                "entry_count": cb["entry_count"],
            }
        )

    items_out = sorted(
        item_buckets.values(),
        key=lambda it: (
            0 if it.get("from_report") else 1,
            -int(it.get("count", 0)),
            it.get("client", ""),
            it.get("item_name", ""),
        ),
    )

    return {
        "version": 1,
        "source_roots": [str(root)],
        "scanned_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "xls_supported": has_xls_support(),
        "templates": templates,
        "clients": clients_out,
        "items": items_out,
        "stats": {
            "client_count": len(clients_out),
            "ledger_count": ledger_count,
            "item_count": len(items_out),
            "skipped_xls_count": skipped_xls_count,
        },
    }


def merge_report_catalogs(
    existing: dict[str, Any] | None,
    incoming: dict[str, Any],
) -> dict[str, Any]:
    """Merge an incoming scan catalog into an existing catalog without losing prior years/folders."""
    if not existing or (not existing.get("clients") and not existing.get("items")):
        return incoming

    base_roots = list(existing.get("source_roots") or [])
    new_roots = list(incoming.get("source_roots") or [])
    is_rescan_same_root = bool(new_roots) and all(r in base_roots for r in new_roots)
    merged_roots = list(base_roots)
    for r in new_roots:
        if r and r not in merged_roots:
            merged_roots.append(r)

    # Merge templates by path
    tpl_by_path: dict[str, dict[str, str]] = {}
    for t in (existing.get("templates") or []) + (incoming.get("templates") or []):
        p = str(t.get("path") or "").strip()
        if p:
            tpl_by_path[p] = dict(t)

    def _merge_unique(a: list[str] | None, b: list[str] | None, limit: int = 10) -> list[str]:
        out: list[str] = []
        for v in (a or []) + (b or []):
            s = str(v or "").strip()
            if s and s not in out:
                out.append(s)
                if len(out) >= limit:
                    break
        return out

    # Merge clients by (corp, name)
    client_map: dict[tuple[str, str], dict[str, Any]] = {}
    for c in existing.get("clients") or []:
        key = (str(c.get("corp") or ""), str(c.get("name") or ""))
        client_map[key] = dict(c)
    for c in incoming.get("clients") or []:
        key = (str(c.get("corp") or ""), str(c.get("name") or ""))
        if key not in client_map:
            client_map[key] = dict(c)
        else:
            ex = client_map[key]
            ex["top_customers"] = _merge_unique(ex.get("top_customers"), c.get("top_customers"), 8)
            ex["requesters"] = _merge_unique(ex.get("requesters"), c.get("requesters"), 8)
            ex["methods"] = _merge_unique(ex.get("methods"), c.get("methods"), 8)
            ex["standards"] = _merge_unique(ex.get("standards"), c.get("standards"), 8)
            ex["report_prefixes"] = _merge_unique(ex.get("report_prefixes"), c.get("report_prefixes"), 8)
            new_dt = str(c.get("latest_date") or "")
            if new_dt >= str(ex.get("latest_date") or ""):
                ex["latest_date"] = new_dt
                if c.get("latest_report_no"):
                    ex["latest_report_no"] = c["latest_report_no"]
            ex_cnt = int(ex.get("entry_count") or 0)
            in_cnt = int(c.get("entry_count") or 0)
            ex["entry_count"] = max(ex_cnt, in_cnt) if is_rescan_same_root else (ex_cnt + in_cnt)

    # Merge items by (corp, client, item_name, method, standard)
    item_map: dict[tuple[str, str, str, str, str], dict[str, Any]] = {}
    for it in existing.get("items") or []:
        ikey = (
            str(it.get("corp") or ""),
            str(it.get("client") or ""),
            str(it.get("item_name") or ""),
            str(it.get("method") or ""),
            str(it.get("standard") or ""),
        )
        item_map[ikey] = dict(it)
    for it in incoming.get("items") or []:
        ikey = (
            str(it.get("corp") or ""),
            str(it.get("client") or ""),
            str(it.get("item_name") or ""),
            str(it.get("method") or ""),
            str(it.get("standard") or ""),
        )
        if ikey not in item_map:
            item_map[ikey] = dict(it)
        else:
            ex = item_map[ikey]
            _remember_item_specs(ex, ex)
            _remember_item_specs(ex, it)
            ex["from_report"] = bool(ex.get("from_report") or it.get("from_report"))
            for field in (
                "customer", "project_name", "dwg_no", "size", "material",
                "thickness", "code_detail", "interpretation", "report_prefix",
            ):
                if it.get(field) and (
                    not ex.get(field)
                    or (it.get("from_report") and _should_fill_report_field(field, ex.get(field), it[field]))
                ):
                    ex[field] = it[field]
            ex["ident_nos"] = _merge_unique(ex.get("ident_nos"), it.get("ident_nos"), 20)
            ex["result_count"] = max(int(ex.get("result_count") or 0), int(it.get("result_count") or 0))
            new_dt = str(it.get("latest_date") or "")
            if new_dt >= str(ex.get("latest_date") or ""):
                ex["latest_date"] = new_dt
                if it.get("latest_report_no"):
                    ex["latest_report_no"] = it["latest_report_no"]
                    ex["latest_report_path"] = it.get("latest_report_path", "")
            ex_cnt = int(ex.get("count") or 0)
            in_cnt = int(it.get("count") or 0)
            ex["count"] = max(ex_cnt, in_cnt) if is_rescan_same_root else (ex_cnt + in_cnt)

    clients_out = sorted(client_map.values(), key=lambda c: (c.get("corp", ""), c.get("name", "")))
    items_out = sorted(
        item_map.values(),
        key=lambda it: (
            0 if it.get("from_report") else 1,
            -int(it.get("count", 0)),
            it.get("client", ""),
            it.get("item_name", ""),
        ),
    )

    prev_ledgers = int((existing.get("stats") or {}).get("ledger_count") or 0)
    in_ledgers = int((incoming.get("stats") or {}).get("ledger_count") or 0)
    return {
        "version": 1,
        "source_roots": merged_roots,
        "scanned_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "xls_supported": has_xls_support(),
        "templates": list(tpl_by_path.values()),
        "clients": clients_out,
        "items": items_out,
        "stats": {
            "client_count": len(clients_out),
            "ledger_count": max(prev_ledgers, in_ledgers) if is_rescan_same_root else (prev_ledgers + in_ledgers),
            "item_count": len(items_out),
            "skipped_xls_count": int((incoming.get("stats") or {}).get("skipped_xls_count") or 0),
            "source_root_count": len(merged_roots),
        },
    }


def scan_single_client_archive(
    root_dir: str,
    client_name: str,
    *,
    existing_catalog: dict[str, Any] | None = None,
    progress_cb: Callable[[str], None] | None = None,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """Scan ALL Excel reports for a single client folder and merge into existing_catalog."""
    root = Path(root_dir)
    if not root.is_dir():
        raise FileNotFoundError(f"폴더를 찾을 수 없습니다: {root_dir}")
    target_norm = str(client_name or "").strip().casefold()
    if not target_norm:
        raise ValueError("거래처명이 비어 있습니다.")

    # Locate matching client folder(s) under corp folders or directly under root
    matches: list[tuple[str, Path]] = []
    for d in sorted(root.iterdir()):
        if not d.is_dir() or any(k in d.name for k in SKIP_FOLDER_KEYWORDS):
            continue
        if any(hint in d.name for hint in CORP_FOLDER_HINTS):
            for sub in sorted(d.iterdir()):
                if sub.is_dir() and sub.name.strip().casefold() == target_norm:
                    matches.append((d.name, sub))
        elif d.name.strip().casefold() == target_norm:
            matches.append(("", d))

    if not matches:
        raise FileNotFoundError(f"'{client_name}' 거래처 폴더를 찾을 수 없습니다: {root_dir}")

    # Build a temporary mini-archive scan using unlimited reports for the matched client(s)
    merged = dict(existing_catalog) if isinstance(existing_catalog, dict) else _empty_catalog()
    merged.setdefault("clients", [])
    merged.setdefault("items", [])
    merged.setdefault("templates", [])
    merged.setdefault("source_roots", [])
    if str(root) not in merged["source_roots"]:
        merged["source_roots"].append(str(root))

    new_items_map: dict[tuple[str, str, str, str, str], dict[str, Any]] = {}
    scanned_files = 0
    for corp_name, client_dir in matches:
        if cancel_event is not None and cancel_event.is_set():
            break
        for dirpath, dirnames, filenames in os.walk(client_dir):
            if cancel_event is not None and cancel_event.is_set():
                break
            dirnames[:] = sorted(d for d in dirnames if not any(k in d for k in SKIP_FOLDER_KEYWORDS))
            for fname in sorted(filenames):
                if cancel_event is not None and cancel_event.is_set():
                    break
                if "발행대장" in fname or fname.startswith("~$"):
                    continue
                if os.path.splitext(fname)[1].lower() not in EXCEL_EXTS:
                    continue
                fpath = Path(dirpath) / fname
                scanned_files += 1
                if progress_cb:
                    progress_cb(f"{client_name} ({scanned_files}개): {fname[:32]}")
                try:
                    entries = _catalog_report_entries(fpath, corp_name=corp_name, client_name=client_dir.name.strip())
                except Exception:
                    continue
                for cover in entries:
                    if not cover or not cover.get("item_name"):
                        continue
                    ikey = (
                        corp_name,
                        client_dir.name.strip(),
                        cover["item_name"],
                        cover.get("method", ""),
                        cover.get("standard", ""),
                    )
                    ex = new_items_map.get(ikey)
                    if ex is None:
                        new_items_map[ikey] = {
                            "corp": corp_name,
                            "client": client_dir.name.strip(),
                            "customer": cover.get("customer", ""),
                            "project_name": cover.get("project_name", ""),
                            "item_name": cover["item_name"],
                            "dwg_no": cover.get("dwg_no", ""),
                            "size": cover.get("size", ""),
                            "material": cover.get("material", ""),
                            "thickness": cover.get("thickness", ""),
                            "method": cover.get("method", ""),
                            "standard": cover.get("standard", ""),
                            "code_detail": cover.get("code_detail", ""),
                            "ident_nos": list(cover.get("ident_nos") or [])[:15],
                            "interpretation": cover.get("interpretation", ""),
                            "result_count": int(cover.get("result_count") or 0),
                            "from_report": True,
                            "report_prefix": cover.get("report_prefix", ""),
                            "latest_date": cover.get("issue_date", ""),
                            "latest_report_no": cover.get("report_no", ""),
                            "latest_report_path": str(fpath),
                            "count": 1,
                        }
                    else:
                        ex["count"] += 1
                        for field in ("size", "material", "thickness", "customer", "project_name", "dwg_no", "code_detail", "interpretation", "report_prefix"):
                            if _should_fill_report_field(field, ex.get(field), cover.get(field)):
                                ex[field] = cover[field]
                        for ident in cover.get("ident_nos") or []:
                            if ident not in ex["ident_nos"] and len(ex["ident_nos"]) < 15:
                                ex["ident_nos"].append(ident)
                        if int(cover.get("result_count") or 0) > ex.get("result_count", 0):
                            ex["result_count"] = int(cover["result_count"])
                    _remember_item_specs(new_items_map[ikey], cover)

    # A single root refresh must preserve this client's items from other registered years.
    kept_items = [it for it in merged["items"] if str(it.get("client") or "").strip().casefold() != target_norm]
    previous_items = [it for it in merged["items"] if str(it.get("client") or "").strip().casefold() == target_norm]
    refreshed = merge_report_catalogs(
        {"items": previous_items, "source_roots": [str(root)]},
        {"items": list(new_items_map.values()), "source_roots": [str(root)]},
    )
    combined_items = kept_items + refreshed["items"]
    combined_items.sort(
        key=lambda it: (
            0 if it.get("from_report") else 1,
            -int(it.get("count", 0)),
            it.get("client", ""),
            it.get("item_name", ""),
        )
    )
    merged["items"] = combined_items
    merged["scanned_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    stats = dict(merged.get("stats") or {})
    stats["item_count"] = len(combined_items)
    stats["last_single_client_files"] = scanned_files
    stats["last_single_client_items"] = len(new_items_map)
    merged["stats"] = stats
    return merged


def import_catalog_clients_to_store(
    catalog: dict[str, Any],
    *,
    profile: SiteProfile | None = None,
) -> dict[str, int]:
    """Import scanned catalog clients into Client & Contract store without duplicating existing names."""
    store = load_client_contract_store(profile)
    existing_names = {str(c.get("name") or "").strip().casefold() for c in store.get("clients", [])}

    added = 0
    skipped = 0
    for entry in catalog.get("clients", []):
        name = str(entry.get("name") or "").strip()
        if not name:
            continue
        if name.casefold() in existing_names:
            skipped += 1
            continue

        note_parts = []
        if entry.get("corp"):
            note_parts.append(f"법인:{entry['corp']}")
        if entry.get("standards"):
            note_parts.append(f"규격:{','.join(entry['standards'])}")
        if entry.get("report_prefixes"):
            note_parts.append(f"번호:{entry['report_prefixes'][0]}")

        upsert_client(
            {
                "name": name,
                "contact_name": (entry.get("requesters") or [""])[0],
                "note": " · ".join(note_parts),
            },
            profile=profile,
        )
        existing_names.add(name.casefold())
        added += 1

    return {"added": added, "skipped": skipped}


def search_catalog_items(
    catalog: dict[str, Any],
    *,
    query: str = "",
    client_name: str = "",
    method: str = "",
    only_from_report: bool = False,
) -> list[dict[str, Any]]:
    """Filter catalog items by keyword, client name, NDT method, and report-only flag."""
    from site_apps.central.src.services.work_history_rates import _client_matches

    q = str(query or "").strip().casefold()
    c_filter = str(client_name or "").strip().casefold()
    m_filter = str(method or "").strip().upper()

    matched: list[dict[str, Any]] = []
    for item in catalog.get("items", []):
        if only_from_report and not item.get("from_report"):
            continue
        if c_filter:
            item_client = str(item.get("client") or "")
            if c_filter not in item_client.casefold() and not _client_matches(item_client, client_name):
                continue
        if m_filter and m_filter != "ALL":
            item_method = str(item.get("method") or "").upper()
            if item_method and item_method != m_filter:
                continue
        if q:
            ident_text = " ".join(str(v) for v in (item.get("ident_nos") or ()) if v)
            haystack = " ".join(
                [
                    *(
                        str(item.get(k) or "")
                        for k in (
                            "corp",
                            "client",
                            "customer",
                            "project_name",
                            "item_name",
                            "dwg_no",
                            "size",
                            "material",
                            "standard",
                            "code_detail",
                            "report_prefix",
                            "latest_report_no",
                        )
                    ),
                    ident_text,
                ]
            ).casefold()
            if q not in haystack:
                continue
        matched.append(item)
    return matched


def report_catalog_match_score(item, context, source_item=None):
    def normalized(value):
        return "".join(str(value or "").casefold().split())

    if not context or any(
        normalized(item.get(key)) != normalized(context.get(field))
        for key, field in (("client", "업체"), ("method", "검사방법"), ("item_name", "품명"))
    ):
        return (0, 0, 0, 0)
    ident = normalized(context.get("Joint No."))
    details = sum(
        bool(normalized(context.get(field)))
        and normalized(context.get(field)) == normalized(item.get(key))
        for key, field in (("dwg_no", "라인번호"), ("material", "재질"), ("size", "관경"))
    )
    standard = normalized(context.get("규격"))
    return (
        2 if item == source_item else 1,
        int(bool(ident) and ident in {normalized(value) for value in item.get("ident_nos") or ()}),
        int(bool(standard) and standard == normalized(item.get("code_detail") or item.get("standard"))),
        details,
    )


def _matching_report_items(catalog: dict[str, Any], client: str, method: str):
    # The company selector uses the managed client label while historical
    # reports may include a legal marker such as ``(주)`` or ``주식회사``.
    # Use the same normalization as the daily-work client matching so those
    # harmless label differences do not hide catalog inspection items.
    from site_apps.central.src.services.work_history_rates import _client_key, _client_matches

    client_key = _client_key(client)
    method_key = method.strip().upper()
    if not client_key or not method_key:
        return
    for item in catalog.get("items", []):
        if not item.get("from_report"):
            continue
        if not _client_matches(item.get("client"), client_key):
            continue
        if str(item.get("method") or "").strip().upper() != method_key:
            continue
        yield item


def report_item_names(catalog: dict[str, Any], client: str, method: str) -> list[str]:
    """Return unique original-report item names for one exact client and method."""
    names: dict[str, str] = {}
    for item in _matching_report_items(catalog, client, method):
        name = str(item.get("item_name") or "").strip()
        if name:
            names.setdefault(name.casefold(), name)
    return sorted(names.values(), key=str.casefold)


def report_item_specs(catalog: dict[str, Any], client: str, method: str, name: str) -> list[tuple[str, str]]:
    name_key = name.strip().casefold()
    if not name_key:
        return []
    specs = set()
    for item in _matching_report_items(catalog, client, method):
        if str(item.get("item_name") or "").strip().casefold() != name_key:
            continue
        for material, size in item.get("item_specs") or [(item.get("material"), item.get("size"))]:
            specs.add((str(material or "").strip(), str(size or "").strip()))
    return sorted(specs)
