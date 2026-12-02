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


def main(argv: list[str] | None = None) -> int:
    src_root = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
    if src_root not in sys.path:
        sys.path.insert(0, src_root)

    parser = argparse.ArgumentParser(description=APP_BRAND_NAME)
    parser.add_argument("--profile", dest="profile_id", default=None)
    parser.add_argument("--pick-profile", action="store_true")
    args, _ = parser.parse_known_args(argv)

    from site_apps.central.src.site_profile import (
        get_profile_data_dir, pick_profile_dialog, set_active_profile_id,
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

    def switch_profile():
        nonlocal next_profile
        selected = pick_profile_dialog(root)
        if not selected or selected == profile_id:
            return
        if not messagebox.askokcancel(
            "프로필 전환",
            "프로필을 전환하면 현재 창을 닫습니다. 작성 중인 내용이 있다면 취소하고 저장해 주세요.",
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

    menu_bar = tk.Menu(root)
    profile_menu = tk.Menu(menu_bar, tearoff=False)
    profile_menu.add_command(label="프로필 전환…", command=switch_profile)
    menu_bar.add_cascade(label="프로필", menu=profile_menu)
    root.configure(menu=menu_bar)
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

