"""Read-only comparison of Sinincheon field work, billing and budget."""
import tkinter as tk
from decimal import DecimalException
from tkinter import messagebox, ttk

from tkcalendar import DateEntry

from ..services.power_daily_profit import daily_statement


def show_statement(app, budget_pair):
    window = tk.Toplevel(app.root)
    window.title("신인천 · 기성 및 일일 손익")
    window.geometry("1080x560")
    window.minsize(910, 440)
    window.transient(app.root)
    panel = ttk.Frame(window, padding=14)
    panel.pack(fill="both", expand=True)
    site = app.site_profile.work_site_name
    bar = ttk.Frame(panel)
    bar.pack(fill="x")
    ttk.Label(bar, text=f"{site}  작업일", font=("Malgun Gothic", 10, "bold")).pack(side="left")
    start, end = (DateEntry(bar, date_pattern="yyyy-mm-dd", width=12) for _ in range(2))
    for box, original in ((start, app.budget_view_start), (end, app.budget_view_end)):
        box.set_date(original.get_date())
        box.pack(side="left", padx=5)
    allocate = tk.BooleanVar(window, False)
    ttk.Checkbutton(bar, text="현재 사후원가를 조회 작업일에 균등 배분 (추정)",
                    variable=allocate, command=lambda: refresh()).pack(side="left", padx=10)
    ttk.Button(bar, text="조회", command=lambda: refresh()).pack(side="right")
    overview = ttk.Label(panel, foreground="#174d82", font=("Malgun Gothic", 10, "bold"))
    overview.pack(anchor="w", pady=(12, 4))
    budget = ttk.Label(panel)
    budget.pack(anchor="w", pady=(0, 10))
    grid = ttk.Frame(panel)
    grid.pack(fill="both", expand=True)
    columns = ("작업일", "건수", "검사비", "기성 반영액", "기록 미연결액", "단가 미연결", "OT 지급액", "배분원가", "추정손익")
    tree = ttk.Treeview(grid, columns=columns, show="headings", selectmode="browse")
    scroll = ttk.Scrollbar(grid, command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    tree.pack(fill="both", expand=True)
    for title, width in zip(columns, (100, 48, 110, 110, 105, 90, 95, 110, 110)):
        tree.heading(title, text=title)
        tree.column(title, width=width, anchor="center" if title == "작업일" else "e")
    tree.tag_configure("loss", foreground="#ac2727")
    tree.tag_configure("total", background="#deedf6", foreground="#123654")
    ttk.Label(panel, justify="left", wraplength=850, text=(
        "금액 단위는 원입니다. 검사비는 일일기록 기준이며 기성 반영액을 매출에 더하지 않습니다.\n"
        "기성 반영액은 승인 회차의 검사금액을 작업일별로 나눈 값입니다. 기록 미연결액도 포함하며 부가세·공제료·기타경비·별도 준공금은 제외합니다.\n"
        "추정손익은 검사비에서 배분원가를 뺀 값입니다. OT는 별도로 차감하지 않습니다. OT를 포함한 사후원가의 대상 기간과 조회 기간이 같을 때만 배분하세요."
    )).pack(anchor="w", pady=(10, 0))

    def refresh():
        tree.delete(*tree.get_children())
        overview.config(text="")
        budget.config(text="")
        try:
            cost = None
            if app.cb_budget_site.get().strip() == site:
                planned, actual = budget_pair(app)
                budget.config(text=f"현재 예산 입력값   사전 실행원가 {planned['cost']:,}원   ·   "
                              f"사후 실행원가 {actual['cost']:,}원 (간접원가 {actual['indirect']:,}원 포함)")
                if allocate.get():
                    cost = actual["cost"]
            elif allocate.get():
                raise ValueError(f"실행예산서 상단에서 {site} 현장을 선택하세요.")
            else:
                budget.config(text=f"실행예산서 상단에서 {site} 현장을 선택하면 사전·사후 원가도 표시됩니다.")
            first, last = start.get_date(), end.get_date()
            days = daily_statement(app.site_profile, app.daily_usage_df, first, last, cost)
        except (ValueError, TypeError, KeyError, OSError, DecimalException, OverflowError) as error:
            overview.config(text="조회 중단 · 자료를 확인해 주세요.")
            messagebox.showwarning("기성·일일 손익", str(error), parent=window)
            return
        if not days:
            overview.config(text="조회 기간에 일일기록과 기성 근거가 없습니다.")
            return
        keys = ("count", "fees", "approved", "missing", "unpriced", "overtime", "cost", "profit")
        def display(label, row, tag):
            values = ["—" if row[k] is None else f"{row[k]:,}" for k in keys]
            tree.insert("", "end", values=(label, *values), tags=(tag,))
        totals = {k: sum(r[k] or 0 for r in days.values()) for k in keys}
        if cost is None:
            totals["cost"] = totals["profit"] = None
        overview.config(text=f"{first} ~ {last}    검사비 {totals['fees']:,}원   ·   기성 반영액 {totals['approved']:,}원"
                        + (f"   ·   추정손익 {totals['profit']:,}원" if cost is not None else ""))
        for day, row in days.items():
            display(day.isoformat(), row, "loss" if (row["profit"] or 0) < 0 else "day")
        display("합계", totals, "total")

    refresh()
