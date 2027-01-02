"""Dedicated brand identity and launcher entry point for the NDT-Pro Multi-Site App."""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
import traceback

APP_BRAND_NAME = "NDT-Pro 통합 자재·비파괴검사 관리"
APP_VERSION = "1.0.0-multi"


def format_window_title(profile) -> str:
    """Return branded window title for multi-site profiles while preserving legacy central title."""
    if getattr(profile, "is_central", False):
        return "자재 및 소모품 관리 시스템 (Material Manager)"
    inv_tag = "공용재고" if getattr(profile, "inventory_mode", "shared") == "shared" else "독립재고"
    display = getattr(profile, "display_name", "") or getattr(profile, "profile_id", "기본")
    if f"({inv_tag})" in display:
        return f"[{APP_BRAND_NAME}] {display}"
    return f"[{APP_BRAND_NAME}] {display} ({inv_tag})"


def populate_profile_switch_menu(menu, current_profile_id: str, on_select_profile, on_open_manager, on_open_diagnostics=None) -> None:
    """Populate a Tk menu with direct one-click profile items plus manager dialog entry."""
    from site_apps.central.src.site_profile import SITE_TYPE_LABELS, list_switchable_profiles

    menu.delete(0, "end")
    current_var = getattr(menu, "_active_profile_var", None)
    if current_var is None:
        import tkinter as tk

        current_var = tk.StringVar(master=menu, value=current_profile_id)
        menu._active_profile_var = current_var
    else:
        current_var.set(current_profile_id)

    for prof in list_switchable_profiles():
        type_label = SITE_TYPE_LABELS.get(prof.site_type, prof.site_type)
        label = f"{prof.display_name}  ({type_label})"
        if prof.profile_id == current_profile_id:
            label = f"{label}  [현재]"
        menu.add_radiobutton(
            label=label,
            variable=current_var,
            value=prof.profile_id,
            command=lambda pid=prof.profile_id: on_select_profile(pid),
        )
    menu.add_separator()
    menu.add_command(label="프로필 선택창 · 관리…", command=on_open_manager)
    if on_open_diagnostics is not None:
        menu.add_command(label="PC 환경 · 경로 자가진단…", command=on_open_diagnostics)


def main(argv: list[str] | None = None) -> int:
    src_root = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
    if src_root not in sys.path:
        sys.path.insert(0, src_root)

    parser = argparse.ArgumentParser(description=APP_BRAND_NAME)
    parser.add_argument("--profile", dest="profile_id", default=None)
    parser.add_argument("--pick-profile", action="store_true")
    args, _ = parser.parse_known_args(argv)

    from site_apps.central.src.site_profile import (
        get_profile_data_dir, load_site_profile, pick_profile_dialog, set_active_profile_id,
    )

    profile_id = args.profile_id
    if args.pick_profile or not profile_id:
        profile_id = pick_profile_dialog()
        if not profile_id:
            return 0

    set_active_profile_id(profile_id)

    import tkinter as tk
    from tkinter import messagebox
    root = tk.Tk()
    root.withdraw()
    try:
        if profile_id == "smb_general":
            get_profile_data_dir()
        from site_apps.central.src.app import MaterialManager

        app = MaterialManager(root, profile_id=profile_id)
    except Exception as exc:
        traceback.print_exc()
        messagebox.showerror("프로필 시작 실패", f"프로필: {profile_id}\n\n{exc}", parent=root)
        root.destroy()
        return 1
    if app.site_profile.is_central:
        root.title(f"{root.title()} · {app.site_profile.display_name}")
    next_profile = None

    def switch_to_profile(selected: str | None):
        nonlocal next_profile
        if not selected or selected == profile_id:
            return
        try:
            target_name = load_site_profile(selected).display_name
        except Exception:
            target_name = selected
        if not messagebox.askokcancel(
            "프로필 전환",
            f"'{target_name}' 프로필로 전환합니다.\n"
            "현재 창을 닫고 새 프로필로 다시 실행합니다.\n"
            "작성 중인 내용이 있다면 취소하고 먼저 저장해 주세요.",
            parent=root,
        ):
            return
        app.on_closing()
        try:
            closed = not root.winfo_exists()
        except tk.TclError:
            closed = True
        if closed:
            next_profile = selected

    def open_profile_manager():
        selected = pick_profile_dialog(root)
        switch_to_profile(selected)

    def open_diagnostics():
        from site_apps.central.src.services.env_diagnostics import open_diagnostics_dialog

        open_diagnostics_dialog(root, default_db_path=getattr(app, "db_path", None))

    def _populate(menu):
        populate_profile_switch_menu(menu, profile_id, switch_to_profile, open_profile_manager, open_diagnostics)

    menu_bar = tk.Menu(root)
    profile_menu = tk.Menu(menu_bar, tearoff=False)
    profile_menu.configure(postcommand=lambda: _populate(profile_menu))
    menu_bar.add_cascade(label="프로필", menu=profile_menu)
    root.configure(menu=menu_bar)
    if hasattr(app, "attach_profile_switcher"):
        app.attach_profile_switcher(_populate)
    root.deiconify()
    try:
        root.mainloop()
    except KeyboardInterrupt:
        try:
            root.destroy()
        except Exception:
            pass
    if next_profile:
        # Keep the launching/debug session alive while the new profile owns its window.
        try:
            return subprocess.run(
                [sys.executable, os.path.abspath(__file__), "--profile", next_profile],
                check=False,
            ).returncode
        except OSError as exc:
            traceback.print_exc()
            error_root = tk.Tk()
            error_root.withdraw()
            try:
                messagebox.showerror("프로필 전환 실패", f"프로필: {next_profile}\n\n{exc}", parent=error_root)
            finally:
                error_root.destroy()
            return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

