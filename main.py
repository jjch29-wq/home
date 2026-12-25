"""지쿠자전거 신고 전용 실행기."""
import os
from pathlib import Path
import tkinter as tk
from tkinter import ttk


def app_folders():
    root = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "GCOO-Report"
    data = root / "data"
    settings = root / "settings"
    for folder in (data, settings):
        folder.mkdir(parents=True, exist_ok=True)
    return data, settings


def main():
    root = tk.Tk()
    root.title("지쿠자전거 신고")
    data, settings = app_folders()
    panel = ttk.Frame(root, padding=20)
    panel.pack(fill="both", expand=True)
    ttk.Label(panel, text="지쿠자전거 신고", font=("맑은 고딕", 15, "bold")).pack(anchor="w")
    ttk.Label(panel, text="신고 기능 개발 준비 중").pack(anchor="w", pady=10)
    ttk.Button(panel, text="자료 폴더 열기", command=lambda: os.startfile(data)).pack(side="left")
    ttk.Button(panel, text="설정 폴더 열기", command=lambda: os.startfile(settings)).pack(side="left", padx=6)
    root.mainloop()


if __name__ == "__main__":
    main()
