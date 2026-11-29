"""Per-profile, per-client NDT report & photo-log template library."""
from __future__ import annotations

from datetime import datetime
import json
import os
import shutil
from typing import Any

from site_apps.central.src.site_profile import (
    SiteProfile,
    get_active_profile,
    get_profile_data_dir,
    get_profiles_root,
)

SUPPORTED_TEMPLATE_MODES: tuple[str, ...] = ("PMI", "RT", "PT", "MT", "UT", "PAUT", "PHOTO", "STATEMENT")
DEFAULT_CLIENT_KEY = "default"
TEMPLATE_CODES = ("KS", "ASME", "ASTM", "JIS", "ISO", "AWS", "API", "EN")


def _template_key(mode: str, code: str = "") -> str:
    mode = mode.strip().upper()
    code = code.strip().upper()
    return f"{mode}:{code}" if code else mode


def _library_paths(profile: SiteProfile | None = None) -> tuple[str, str]:
    active = profile or get_active_profile()
    data_dir = get_profile_data_dir(active)
    if data_dir:
        templates_dir = os.path.join(os.path.dirname(data_dir), "templates")
        registry_path = os.path.join(data_dir, "template_library.json")
    else:
        base_dir = os.path.abspath(os.path.join(get_profiles_root(), "central"))
        templates_dir = os.path.join(base_dir, "templates")
        registry_path = os.path.join(base_dir, "template_library.json")
    os.makedirs(templates_dir, exist_ok=True)
    os.makedirs(os.path.dirname(registry_path), exist_ok=True)
    return registry_path, templates_dir


def _load_registry(profile: SiteProfile | None = None) -> dict[str, Any]:
    registry_path, _ = _library_paths(profile)
    if not os.path.isfile(registry_path):
        return {"version": 1, "entries": {}}
    try:
        with open(registry_path, "r", encoding="utf-8") as stream:
            data = json.load(stream)
        if isinstance(data, dict) and isinstance(data.get("entries"), dict):
            return data
    except (OSError, ValueError, TypeError):
        pass
    return {"version": 1, "entries": {}}


def _save_registry(data: dict[str, Any], profile: SiteProfile | None = None) -> None:
    registry_path, _ = _library_paths(profile)
    tmp_path = registry_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
    os.replace(tmp_path, registry_path)


def convert_xls_to_xlsx(source_xls_path: str, target_xlsx_path: str) -> str:
    """Convert a legacy .xls template into .xlsx via Windows Excel COM (read-only on source)."""
    src = os.path.abspath(source_xls_path)
    dst = os.path.abspath(target_xlsx_path)
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "구형 .xls 파일을 .xlsx로 자동 변환하려면 pywin32(Excel COM)가 필요합니다. "
            "엑셀에서 해당 파일을 .xlsx로 저장한 뒤 등록해 주세요."
        ) from exc

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(src, ReadOnly=True)
        # 51 = xlOpenXMLWorkbook (.xlsx)
        wb.SaveAs(dst, FileFormat=51)
    except Exception as exc:
        raise RuntimeError(
            f".xls → .xlsx 변환에 실패했습니다 ({exc}). "
            "엑셀에서 .xlsx로 저장한 뒤 다시 등록해 주세요."
        ) from exc
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
    return dst


def register_template(
    source_path: str,
    mode: str,
    *,
    client_id: str | None = None,
    code: str = "",
    description: str = "",
    copy_into_library: bool = True,
    profile: SiteProfile | None = None,
) -> dict[str, Any]:
    mode_up = str(mode or "").strip().upper()
    code = code.strip().upper()
    if code and code not in TEMPLATE_CODES:
        raise ValueError(f"지원하지 않는 적용 코드입니다: {code}")
    if mode_up not in SUPPORTED_TEMPLATE_MODES:
        raise ValueError(f"지원하지 않는 템플릿 모드입니다: {mode}")
    if not source_path or not os.path.isfile(source_path):
        raise FileNotFoundError(f"템플릿 파일을 찾을 수 없습니다: {source_path}")

    client_key = str(client_id or "").strip() or DEFAULT_CLIENT_KEY
    _, templates_dir = _library_paths(profile)
    converted_from_xls = False

    if copy_into_library:
        target_dir = os.path.join(templates_dir, client_key, code) if code else os.path.join(templates_dir, client_key)
        os.makedirs(target_dir, exist_ok=True)
        stem, ext = os.path.splitext(os.path.basename(source_path))
        ext = ext or ".xlsx"
        target_ext = ".xlsx" if ext.lower() == ".xls" else ext
        prefix_name = f"{mode_up}_{stem}" if not stem.upper().startswith(mode_up) else stem
        stored_path = os.path.join(target_dir, prefix_name + target_ext)
        if ext.lower() == ".xls":
            convert_xls_to_xlsx(source_path, stored_path)
            converted_from_xls = True
        elif os.path.abspath(source_path) != os.path.abspath(stored_path):
            shutil.copy2(source_path, stored_path)
    else:
        stored_path = os.path.abspath(source_path)

    registry = _load_registry(profile)
    client_bucket = registry["entries"].setdefault(client_key, {})
    entry = {
        "client_id": client_key,
        "mode": mode_up,
        "code": code,
        "path": stored_path,
        "filename": os.path.basename(stored_path),
        "description": description.strip(),
        "converted_from_xls": converted_from_xls,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    client_bucket[_template_key(mode_up, code)] = entry
    _save_registry(registry, profile)
    return entry


def resolve_template(
    mode: str,
    *,
    client_id: str | None = None,
    code: str = "",
    profile: SiteProfile | None = None,
) -> dict[str, Any] | None:
    """Resolve client-specific template first, falling back to profile default template."""
    key_for_mode = _template_key(mode, code)
    registry = _load_registry(profile)
    entries = registry.get("entries", {})

    candidates = []
    if client_id and str(client_id).strip():
        candidates.append(str(client_id).strip())
    if DEFAULT_CLIENT_KEY not in candidates:
        candidates.append(DEFAULT_CLIENT_KEY)

    for key in candidates:
        entry = entries.get(key, {}).get(key_for_mode)
        if isinstance(entry, dict) and entry.get("path") and os.path.isfile(entry["path"]):
            return dict(entry)
    return None


def resolve_template_for_client_name(
    mode: str,
    client_name: str | None = None,
    *,
    code: str = "",
    profile: SiteProfile | None = None,
) -> dict[str, Any] | None:
    """Resolve template by client display name (via Client Master lookup) with DEFAULT fallback."""
    client_id = None
    target_name = str(client_name or "").strip().casefold()
    if target_name:
        try:
            from site_apps.central.src.services.client_contract_store import load_client_contract_store
            store = load_client_contract_store(profile)
            for cli in store.get("clients", []):
                if str(cli.get("name") or "").strip().casefold() == target_name:
                    client_id = cli.get("client_id")
                    break
        except Exception:
            pass
    return resolve_template(mode, client_id=client_id, code=code, profile=profile)


def register_catalog_default_templates(
    catalog: dict[str, Any],
    *,
    profile: SiteProfile | None = None,
) -> list[dict[str, Any]]:
    """Register discovered archive templates (e.g. ＊성적서 양식/MT.xlsx, PT.xlsx) as DEFAULT templates."""
    registered: list[dict[str, Any]] = []
    for tpl in catalog.get("templates") or []:
        mode = str(tpl.get("mode") or "").strip().upper()
        path = str(tpl.get("path") or "").strip()
        if mode not in SUPPORTED_TEMPLATE_MODES or not path or not os.path.isfile(path):
            continue
        entry = register_template(
            path,
            mode,
            client_id=DEFAULT_CLIENT_KEY,
            description="스캔된 표준 양식 자동 등록",
            copy_into_library=True,
            profile=profile,
        )
        registered.append(entry)
    return registered


def list_templates(
    *,
    client_id: str | None = None,
    profile: SiteProfile | None = None,
) -> list[dict[str, Any]]:
    registry = _load_registry(profile)
    entries = registry.get("entries", {})
    result: list[dict[str, Any]] = []
    if client_id:
        bucket = entries.get(str(client_id).strip(), {})
        for mode in sorted(bucket):
            result.append(dict(bucket[mode]))
        return result
    for key in sorted(entries):
        for mode in sorted(entries[key]):
            result.append(dict(entries[key][mode]))
    return result


def remove_template(
    mode: str,
    *,
    client_id: str | None = None,
    code: str = "",
    profile: SiteProfile | None = None,
) -> bool:
    key_for_mode = _template_key(mode, code)
    client_key = str(client_id or "").strip() or DEFAULT_CLIENT_KEY
    registry = _load_registry(profile)
    bucket = registry.get("entries", {}).get(client_key)
    if not isinstance(bucket, dict) or key_for_mode not in bucket:
        return False
    del bucket[key_for_mode]
    if not bucket:
        del registry["entries"][client_key]
    _save_registry(registry, profile)
    return True

