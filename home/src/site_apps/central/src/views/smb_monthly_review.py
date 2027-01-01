"""SMB monthly review. No changes to invoices or stock."""
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.smb_monthly_review import review_month


def open_review(app):
    year, month, company = (widget.get().strip() or "전체" for widget in (
        app.cb_filter_year, app.cb_filter_month, app.cb_filter_site_monthly))
    try:
        result = review_month(app.daily_usage_df, year, month, company)
    except ValueError as error:
        messagebox.showwarning("월 마감 점검", str(error), parent=app.root)
        return
    issues = result["issues"]
    window = tk.Toplevel(app.root)
    window.title("월 마감 점검 · 중소업체")
    window.geometry(f"{min(1370, window.winfo_screenwidth()-80)}x520")
    window.transient(app.root)
    panel = ttk.Frame(window, padding=14)
    panel.pack(fill="both", expand=True)
    panel.columnconfigure(0, weight=1)
    panel.rowconfigure(2, weight=1)
    period = f"{year}년" if year != "전체" else "전체 연도"
    period += f" {month}월" if month != "전체" else " 전체 월"
    ttk.Label(panel, text=f"{period}   ·   시공사 {company}   ·   전체 검사방법 및 자재",
              font=("맑은 고딕", 12, "bold")).grid(row=0, sticky="w")
    summary = (f"기간 내 {result['checked']:,}건    기간 미상 {result['undated']:,}건"
               f"    확인 대상 {len(issues):,}건")
    if not issues:
        summary += "    점검 항목에 이상이 없습니다." if result["checked"] else "    점검할 기록이 없습니다."
    status = ttk.Label(panel, text=summary, foreground="#963800" if issues else "#126244")
    status.grid(row=1, sticky="w", pady=10)
    columns = [
        ("index", "기록 ID", 72), ("day", "날짜", 98), ("company", "시공사", 138),
        ("problems", "확인 항목", 290), ("method", "방법", 62), ("item", "검사품명", 110),
        ("qty", "검사량", 72), ("rate", "단가", 85), ("fee", "검사비", 94),
        ("trip", "출장비", 85), ("lump", "일식", 85), ("report", "성적서번호", 128)]
    tree = ttk.Treeview(panel, columns=[c[0] for c in columns], show="headings", selectmode="browse")
    tree.grid(row=2, column=0, sticky="nsew")
    for key, title, width in columns:
        tree.heading(key, text=title)
        tree.column(key, width=width, minwidth=width, anchor="e" if key in (
            "qty", "rate", "fee", "trip", "lump") else "w")
    vertical = ttk.Scrollbar(panel, command=tree.yview)
    vertical.grid(row=2, column=1, sticky="ns")
    horizontal = ttk.Scrollbar(panel, orient="horizontal", command=tree.xview)
    horizontal.grid(row=3, sticky="ew")
    tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    for row in issues:
        values = []
        for key, _, _ in columns:
            value = row[key]
            if key == "problems":
                value = " · ".join(value)
            elif isinstance(value, float):
                value = f"{value:,}".removesuffix(".0")
            values.append(value)
        tree.insert("", "end", values=values)
    detail = ttk.Label(panel, text="행을 선택하면 확인 항목 전체가 표시됩니다.", wraplength=900)
    detail.grid(row=4, sticky="w", pady=8)

    def describe(event):
        if tree.selection():
            row = issues[tree.index(tree.selection()[0])]
            detail.configure(text=f"기록 {row['index']}    " + " · ".join(row["problems"]))

    tree.bind("<<TreeviewSelect>>", describe)
    ttk.Label(panel, text="기간 미상은 모든 날짜에서 별도 조회합니다. 중복 의심과 금액 차이는 원본을 확인하세요. "
              "이 점검은 기록을 수정하거나 마감을 확정하지 않습니다.", wraplength=920).grid(row=5, sticky="w")
    ttk.Button(panel, text="닫기", command=window.destroy).grid(row=6, sticky="e")
    window.bind("<Escape>", lambda event: window.destroy())
