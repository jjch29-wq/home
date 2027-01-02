"""Self-diagnostics for PC environment, packages, profile data paths, backups, and locks."""
from __future__ import annotations

import importlib
import os
import platform
import sys
from pathlib import Path
from typing import Any

from site_apps.central.src.data_sync import get_business_data_dir, get_external_data_root
from site_apps.central.src.services.inventory_backup import versions as inventory_backup_versions
from site_apps.central.src.site_profile import (
    SITE_TYPE_LABELS,
    get_profile_data_dir,
    list_switchable_profiles,
    resolve_inventory_path,
    resolve_operations_db_path,
)

REQUIRED_PACKAGES: tuple[tuple[str, str, bool], ...] = (
    ("pandas", "pandas", True),
    ("numpy", "numpy", True),
    ("openpyxl", "openpyxl", True),
    ("tkcalendar", "tkcalendar", True),
    ("xlsxwriter", "xlsxwriter", True),
    ("PIL", "Pillow", True),
    ("fitz", "PyMuPDF (PDF 병합용 선택)", False),
)


def _check_packages() -> list[dict[str, Any]]:
    results = []
    for mod_name, label, required in REQUIRED_PACKAGES:
        try:
            mod = importlib.import_module(mod_name)
            version = getattr(mod, "__version__", "") or "installed"
            results.append({"name": label, "required": required, "ok": True, "detail": str(version)})
        except Exception as exc:
            results.append({"name": label, "required": required, "ok": False, "detail": type(exc).__name__})
    return results


def _find_lock_files(folder: Path) -> list[str]:
    if not folder.is_dir():
        return []
    locks = []
    try:
        for entry in folder.iterdir():
            if entry.is_file() and entry.name.endswith(".lock"):
                locks.append(entry.name)
    except OSError:
        pass
    return sorted(locks)


def run_diagnostics(default_db_path: str | None = None) -> dict[str, Any]:
    """Collect read-only health information for the current PC and all active profiles."""
    src_dir = Path(__file__).resolve().parents[1]
    cloud_root = get_external_data_root()
    business_dir = get_business_data_dir()
    base_inventory = default_db_path or os.path.join(business_dir, "Material_Inventory.xlsx")
    if not os.path.isfile(base_inventory):
        fallback = src_dir.parent / "data" / "Material_Inventory.xlsx"
        if fallback.is_file():
            base_inventory = str(fallback)

    packages = _check_packages()
    issues: list[str] = []
    warnings: list[str] = []

    for pkg in packages:
        if not pkg["ok"]:
            if pkg["required"]:
                issues.append(f"필수 패키지 누락: {pkg['name']}")
            else:
                warnings.append(f"선택 패키지 미설치: {pkg['name']}")

    if cloud_root and not os.path.isdir(cloud_root):
        issues.append(f"클라우드 데이터 폴더에 접근할 수 없습니다: {cloud_root}")

    profiles_report = []
    for prof in list_switchable_profiles():
        inv_path = resolve_inventory_path(prof, base_inventory)
        ops_error = ""
        try:
            ops_path = resolve_operations_db_path(prof, inv_path)
        except Exception as exc:
            ops_path = ""
            ops_error = str(exc)
            issues.append(f"[{prof.display_name}] {exc}")
        try:
            raw_data_dir = business_dir if prof.is_central else get_profile_data_dir(prof)
            data_dir = Path(raw_data_dir) if raw_data_dir else Path(inv_path).parent
        except Exception as exc:
            data_dir = Path(inv_path).parent
            if not ops_error:
                issues.append(f"[{prof.display_name}] {exc}")
        inv_exists = os.path.isfile(inv_path)
        ops_exists = bool(ops_path) and os.path.isfile(ops_path)
        inv_backups = len(inventory_backup_versions(inv_path, include_rescue=True)) if inv_exists else 0
        ops_backup_dir = (Path(ops_path).parent / "backups" / Path(ops_path).stem) if ops_path else None
        ops_backups = len(list(ops_backup_dir.glob("*.xlsx"))) if (ops_backup_dir and ops_backup_dir.is_dir()) else 0
        locks = _find_lock_files(data_dir)
        if ops_path and Path(ops_path).parent != data_dir:
            locks = sorted(set(locks + _find_lock_files(Path(ops_path).parent)))

        if not inv_exists:
            issues.append(f"[{prof.display_name}] 재고 파일 없음: {inv_path}")
        if not prof.is_central and not ops_error and not ops_exists:
            warnings.append(f"[{prof.display_name}] 업무 파일(Operations_Data.xlsx) 아직 미생성: {ops_path}")
        if locks:
            warnings.append(f"[{prof.display_name}] 잔여 잠금 파일 감지: {', '.join(locks)}")

        profiles_report.append({
            "profile_id": prof.profile_id,
            "display_name": prof.display_name,
            "site_type_label": SITE_TYPE_LABELS.get(prof.site_type, prof.site_type),
            "inventory_mode": prof.inventory_mode,
            "inventory_path": inv_path,
            "inventory_exists": inv_exists,
            "inventory_backups": inv_backups,
            "operations_path": ops_path or f"(연결 오류: {ops_error})",
            "operations_exists": ops_exists,
            "operations_backups": ops_backups,
            "data_dir": str(data_dir),
            "locks": locks,
        })

    return {
        "ok": len(issues) == 0,
        "python_version": platform.python_version(),
        "python_executable": sys.executable,
        "cloud_root": cloud_root or "(로컬 기본 경로)",
        "business_dir": business_dir,
        "packages": packages,
        "profiles": profiles_report,
        "issues": issues,
        "warnings": warnings,
    }


def format_diagnostics_report(report: dict[str, Any]) -> str:
    """Format diagnostic results into a readable Korean checklist."""
    status = "정상 (실행 준비 완료)" if report["ok"] else f"점검 필요 (오류 {len(report['issues'])}건)"
    lines = [
        f"=== NDT-Pro PC 환경 · 경로 자가진단 ({status}) ===",
        f"Python : {report['python_version']} ({report['python_executable']})",
        f"데이터 루트 : {report['cloud_root']}",
        f"운영 폴더 : {report['business_dir']}",
        "",
        "[1. 패키지 점검]",
    ]
    for pkg in report["packages"]:
        mark = "OK" if pkg["ok"] else ("FAIL" if pkg["required"] else "SKIP")
        lines.append(f"  [{mark}] {pkg['name']} : {pkg['detail']}")

    lines.append("")
    lines.append("[2. 사업장 프로필 · 파일 · 백업 상태]")
    for item in report["profiles"]:
        inv_mark = "OK" if item["inventory_exists"] else "없음"
        ops_mark = "OK" if item["operations_exists"] else "미생성"
        lines.append(f"  - {item['display_name']} ({item['site_type_label']} · {item['profile_id']})")
        lines.append(f"      재고({inv_mark}, 백업 {item['inventory_backups']}개): {item['inventory_path']}")
        if item["operations_path"] != item["inventory_path"]:
            lines.append(f"      업무({ops_mark}, 백업 {item['operations_backups']}개): {item['operations_path']}")
        if item["locks"]:
            lines.append(f"      주의: 잠금 파일 감지 ({', '.join(item['locks'])})")

    if report["issues"]:
        lines.append("")
        lines.append("[3. 해결 필요 항목]")
        for issue in report["issues"]:
            lines.append(f"  ! {issue}")

    if report["warnings"]:
        lines.append("")
        lines.append("[참고 / 주의 항목]")
        for warn in report["warnings"]:
            lines.append(f"  * {warn}")

    return "\n".join(lines)


def open_diagnostics_dialog(parent, default_db_path: str | None = None) -> None:
    """Show the read-only environment diagnostics dialog inside the Tk desktop app."""
    import tkinter as tk
    from tkinter import ttk

    report = run_diagnostics(default_db_path=default_db_path)
    text = format_diagnostics_report(report)

    win = tk.Toplevel(parent)
    win.title("NDT-Pro PC 환경 · 경로 자가진단")
    win.transient(parent)
    win.geometry("760x540")

    body = ttk.Frame(win, padding=10)
    body.pack(fill="both", expand=True)

    box = tk.Text(body, wrap="word", font=("Consolas", 10), padx=10, pady=8)
    sb = ttk.Scrollbar(body, orient="vertical", command=box.yview)
    box.configure(yscrollcommand=sb.set)
    box.insert("1.0", text)
    box.configure(state="disabled")
    box.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    footer = ttk.Frame(win, padding=(10, 0, 10, 10))
    footer.pack(fill="x")

    def copy_to_clipboard():
        win.clipboard_clear()
        win.clipboard_append(text)

    ttk.Button(footer, text="진단 결과 복사", command=copy_to_clipboard).pack(side="left")
    ttk.Button(footer, text="닫기", command=win.destroy).pack(side="right")
    win.bind("<Escape>", lambda _e: win.destroy())


if __name__ == "__main__":
    src_root = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", ".."))
    if src_root not in sys.path:
        sys.path.insert(0, src_root)
    result = run_diagnostics()
    print(format_diagnostics_report(result))
    raise SystemExit(0 if result["ok"] else 1)
