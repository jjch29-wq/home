"""Externalized reference data (welder roster & expected quantities) for Central site.

Stored as a standalone JSON file (``central_reference_data.json``) beside the
shared work-log history so changes made in the UI persist across PCs without
modifying source code.
"""

from __future__ import annotations

import json
import logging
import os
import shutil
import tempfile
from pathlib import Path
from typing import Any, Mapping

from .runtime_config import replace_runtime_file


logger = logging.getLogger(__name__)

SCHEMA_VERSION = 1
REFERENCE_FILENAME = "central_reference_data.json"

DEFAULT_CONTRACT_INFO: dict[str, str] = {
    "contract_name": "2026년 중앙지사 열수송관 비파괴검사용역 단가계약",
    "branch_name": "중앙지사",
    "client_name": "한국지역난방공사",
    "doc_num": "월간용역진도보고서 01호",
}

DEFAULT_WELDER_NAMES: dict[str, str] = {
    "W-2024-A-03": "김진철",
    "W-2026-A-03": "김충환",
    "W-2024-A-33": "김태웅",
    "W-2023-A-27": "박은식",
    "W-2024-A-31": "배준형",
    "W-2026-A-04": "서병오",
    "W-2026-A-05": "선성문",
    "W-2024-A-46": "신상원",
    "W-2026-A-06": "이신희",
    "W-2023-A-25": "이종군",
    "W-2024-A-32": "이진우",
    "W-2024-A-28": "임황제",
    "W-2023-A-28": "하선종",
    "W-2024-A-01": "허동욱",
    "W-2026-A-07": "황규창",
    "W-2026-A-08": "황성철",
    "W-2024-A-47": "황수인",
    "W-2024-A-30": "임범철",
    "W-2024-A-07": "강성엽",
    "W-2024-A-10": "박상길",
    "W-2024-A-44": "정경훈",
    "W-2023-A-34": "강대용",
    "W-2024-A-29": "이정철",
    "W-2024-A-17": "이두월",
    "W-2024-A-15": "이정규",
    "W-2024-A-12": "송명섭",
    "W-2024-A-09": "김영기",
    "W-2024-A-08": "김병규",
    "W-2024-A-05": "이일재",
    "W-2026-A-10": "임범준",
    "W-2024-A-04": "주정용",
    "W-2026-A-02": "이봉준",
    "W-2026-A-09": "김종필",
    "W-2024-A-22": "김영준",
    "W-2024-A-36": "노정래",
    "W-2026-A-22": "황의식",
    "W-2026-A-20": "박은식",
    "W-2026-A-21": "이종군",
    "W-2026-A-23": "이동수",
    "W-2026-A-19": "김태영",
}

# 갱신 재발급으로 만료된 구 용접사 번호: 과거 이력/보고서 성명 조회용으로 welders에는 유지하되
# 신규 작업일보 드롭다운 선택 목록에서는 제외한다.
DEFAULT_SUPERSEDED_WELDER_IDS: frozenset[str] = frozenset({
    "W-2023-A-25",  # 이종군 -> W-2026-A-21
    "W-2023-A-27",  # 박은식 -> W-2026-A-20
})

EXPECTED_QTY_ORDER: tuple[tuple[str, str], ...] = (
    ("PAUT", "300A이상"),
    ("PAUT", "300A이상-야간"),
    ("PAUT", "250A"),
    ("PAUT", "250A-야간"),
    ("PAUT", "200A"),
    ("PAUT", "200A-야간"),
    ("PAUT", "150A~125A"),
    ("PAUT", "150A~125A-야간"),
    ("PAUT", "100A이하"),
    ("PAUT", "100A이하-야간"),
    ("PAUT", "소계"),
    ("RT", "150A~100A"),
    ("RT", "150A~100A-야간"),
    ("RT", "80A이하"),
    ("RT", "80A이하-야간"),
    ("RT", "소계"),
    ("MT", "전체(주간)"),
    ("MT", "전체(야간)"),
    ("PT", "전체(주간)"),
    ("PT", "전체(야간)"),
)

DEFAULT_EXPECTED_QUANTITIES: dict[str, str] = {
    "PAUT_300A이상": "129",
    "PAUT_300A이상-야간": "624",
    "PAUT_250A": "4",
    "PAUT_250A-야간": "1",
    "PAUT_200A": "4",
    "PAUT_200A-야간": "2",
    "PAUT_150A~125A": "1",
    "PAUT_150A~125A-야간": "1",
    "PAUT_100A이하": "1",
    "PAUT_100A이하-야간": "1",
    "PAUT_소계": "768",
    "RT_150A~100A": "293",
    "RT_150A~100A-야간": "43",
    "RT_80A이하": "105",
    "RT_80A이하-야간": "49",
    "RT_소계": "490",
    "MT_전체(주간)": "26",
    "MT_전체(야간)": "1",
    "PT_전체(주간)": "26",
    "PT_전체(야간)": "1",
}

_PAUT_SUBTOTAL_KEYS = tuple(
    f"{m}_{s}" for m, s in EXPECTED_QTY_ORDER if m == "PAUT" and s != "소계"
)
_RT_SUBTOTAL_KEYS = tuple(
    f"{m}_{s}" for m, s in EXPECTED_QTY_ORDER if m == "RT" and s != "소계"
)


def _format_qty_number(total: float) -> str:
    if abs(total - round(total)) < 1e-9:
        return str(int(round(total)))
    return f"{total:.4f}".rstrip("0").rstrip(".")


def _parse_qty_float(value: object) -> float:
    text = str(value or "").replace(",", "").strip()
    if not text or text == "-":
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def recalculate_expected_subtotals(quantities: Mapping[str, object]) -> dict[str, str]:
    """Normalize expected quantity strings and recompute PAUT/RT subtotals."""
    merged: dict[str, str] = dict(DEFAULT_EXPECTED_QUANTITIES)
    for key, val in (quantities or {}).items():
        clean_key = str(key or "").strip()
        if not clean_key:
            continue
        clean_val = str(val or "").replace(",", "").strip()
        if clean_val != "":
            merged[clean_key] = clean_val

    paut_total = sum(_parse_qty_float(merged.get(k, "0")) for k in _PAUT_SUBTOTAL_KEYS)
    rt_total = sum(_parse_qty_float(merged.get(k, "0")) for k in _RT_SUBTOTAL_KEYS)
    merged["PAUT_소계"] = _format_qty_number(paut_total)
    merged["RT_소계"] = _format_qty_number(rt_total)
    return merged


def normalize_reference_data(payload: Mapping[str, Any] | None) -> dict[str, Any]:
    """Return a clean, schema-valid reference data dict."""
    raw = payload if isinstance(payload, Mapping) else {}

    raw_welders = raw.get("welders")
    if isinstance(raw_welders, Mapping) and raw_welders:
        welders: dict[str, str] = {}
        for wid, name in raw_welders.items():
            clean_id = str(wid or "").strip().upper()
            clean_name = str(name or "").strip()
            if clean_id and clean_name:
                welders[clean_id] = clean_name
        if not welders:
            welders = dict(DEFAULT_WELDER_NAMES)
    else:
        welders = dict(DEFAULT_WELDER_NAMES)

    raw_superseded = raw.get("superseded_welder_ids")
    if isinstance(raw_superseded, (list, tuple, set, frozenset)):
        superseded = sorted({
            str(wid or "").strip().upper()
            for wid in raw_superseded
            if str(wid or "").strip()
        })
    else:
        superseded = sorted(DEFAULT_SUPERSEDED_WELDER_IDS)

    raw_expected = raw.get("expected_quantities")
    if isinstance(raw_expected, Mapping):
        expected = recalculate_expected_subtotals(raw_expected)
    else:
        expected = dict(DEFAULT_EXPECTED_QUANTITIES)

    raw_contract = raw.get("contract_info")
    contract_info: dict[str, str] = dict(DEFAULT_CONTRACT_INFO)
    if isinstance(raw_contract, Mapping):
        for field in DEFAULT_CONTRACT_INFO:
            val = str(raw_contract.get(field, "") or "").strip()
            if val:
                contract_info[field] = val

    return {
        "schema_version": SCHEMA_VERSION,
        "contract_info": contract_info,
        "welders": welders,
        "superseded_welder_ids": superseded,
        "expected_quantities": expected,
    }


def reference_data_path(
    history_path: os.PathLike[str] | str | None = None,
) -> Path:
    """Resolve the central_reference_data.json path beside the active history file."""
    if history_path:
        return Path(history_path).resolve().parent / REFERENCE_FILENAME
    try:
        from .data_sync import get_history_path
        resolved = get_history_path()
        if resolved:
            return Path(resolved).resolve().parent / REFERENCE_FILENAME
    except Exception:
        pass
    return Path(__file__).resolve().parent.parent / "data" / REFERENCE_FILENAME


def _backup_path(path: Path) -> Path:
    return path.with_name(f"{path.name}.bak")


def _read_json(path: Path) -> dict[str, Any] | None:
    try:
        with path.open("r", encoding="utf-8") as stream:
            payload = json.load(stream)
    except (OSError, json.JSONDecodeError, UnicodeError):
        return None
    if not isinstance(payload, dict):
        return None
    return normalize_reference_data(payload)


def load_reference_data(
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> dict[str, Any]:
    """Load central reference data, recovering from .bak or shipping defaults."""
    target = Path(path).resolve() if path else reference_data_path(history_path)
    data = _read_json(target)
    if data is not None:
        return data

    backup = _read_json(_backup_path(target))
    if backup is not None:
        logger.warning("Reference data was unreadable; recovered from backup: %s", target)
        try:
            save_reference_data(backup, path=target)
        except OSError:
            pass
        return backup

    return normalize_reference_data(None)


def save_reference_data(
    payload: Mapping[str, Any],
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> dict[str, Any]:
    """Atomically save central reference data, retaining the last valid version as .bak."""
    target = Path(path).resolve() if path else reference_data_path(history_path)
    clean = normalize_reference_data(payload)

    target.parent.mkdir(parents=True, exist_ok=True)
    if _read_json(target) is not None:
        backup = _backup_path(target)
        backup_temp = backup.with_name(f".{backup.name}.tmp")
        shutil.copy2(target, backup_temp)
        replace_runtime_file(backup_temp, backup)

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
            json.dump(clean, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        replace_runtime_file(temp_path, target)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return clean


def get_contract_info(
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> dict[str, str]:
    return dict(load_reference_data(path, history_path=history_path)["contract_info"])


def get_welder_names(
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> dict[str, str]:
    return dict(load_reference_data(path, history_path=history_path)["welders"])


def get_superseded_welder_ids(
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> frozenset[str]:
    return frozenset(load_reference_data(path, history_path=history_path)["superseded_welder_ids"])


def get_expected_quantities(
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> dict[str, str]:
    return dict(load_reference_data(path, history_path=history_path)["expected_quantities"])


def get_expected_quantities_by_pair(
    path: os.PathLike[str] | str | None = None,
    *,
    history_path: os.PathLike[str] | str | None = None,
) -> dict[tuple[str, str], str]:
    flat = get_expected_quantities(path, history_path=history_path)
    result: dict[tuple[str, str], str] = {}
    for method, spec in EXPECTED_QTY_ORDER:
        key = f"{method}_{spec}"
        if key in flat:
            result[(method, spec)] = flat[key]
    return result

