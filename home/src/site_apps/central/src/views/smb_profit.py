"""SMB monthly cost entry and profit reports."""
from datetime import date
import re
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.client_contract_store import load_client_contract_store
from site_apps.central.src.services.smb_profit import COSTS, analyze, save_cost, summarize


def _money(value):
    return "—" if value is None else f"{value:,}"


def _margin(value):
    return "—" if value is None else f"{value:.1f}%"


def open_profit(app):
    if app.site_profile.site_type != "smb_general":
        return
    current = getattr(app, "_smb_profit_window", None)
    if current is not None and current.winfo_exists():
        current.refresh()
        current.deiconify()
        current.lift()
        return current
    app._smb_profit_window = ProfitWindow(app)
    return app._smb_profit_window


class ProfitWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.profile = app.site_profile
        self.filters = tuple(w.get().strip() or "전체" for w in (
            app.cb_filter_year, app.cb_filter_month, app.cb_filter_site_monthly))
        self.title("중소업체 손익 분석")
        self.transient(app.root)
        self.geometry(f"{min(1310, self.winfo_screenwidth()-80)}x{min(620, self.winfo_screenheight()-90)}")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        bar = ttk.Frame(body)
        bar.pack(fill="x")
        self.mode = tk.StringVar(self, "상세")
        for name in ("상세", "업체별", "월별"):
            ttk.Radiobutton(bar, text=name, value=name, variable=self.mode,
                            command=self.render).pack(side="left", padx=5)
        ttk.Button(bar, text="새로고침", command=self.refresh).pack(side="right")
        self.edit_button = ttk.Button(bar, text="선택 원가 입력·수정", command=self.edit, style="Primary.TButton")
        self.edit_button.pack(side="right", padx=5)
        self.add_button = ttk.Button(bar, text="원가 추가", command=lambda: self.edit(new=True))
        self.add_button.pack(side="right")
        y, m, c = self.filters
        ttk.Label(body, text=f"연도 {y}    월 {m}    시공사 {c}    ·    전체 검사방법 및 자재    ·    단위 원").pack(
            anchor="w", pady=(12, 3))
        self.summary = ttk.Label(body, font=("맑은 고딕", 12, "bold"), foreground="#154B75")
        self.summary.pack(anchor="w", pady=6)
        self.notice = ttk.Label(body, foreground="#984000")
        self.notice.pack(anchor="w", pady=(0, 8))
        frame = ttk.Frame(body)
        frame.pack(fill="both", expand=True)
        columns = ("작업월", "시공사", "매출", *COSTS, "총원가", "손익", "이익률", "상태")
        self.tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        for i, key in enumerate(columns):
            width = (80, 160, 110, 98, 98, 98, 98, 110, 110, 78, 130)[i]
            self.tree.heading(key, text=key)
            self.tree.column(key, width=width, minwidth=width, anchor="e" if 2 <= i <= 9 else "w")
        self.tree.tag_configure("missing", foreground="#8C4C00")
        self.tree.tag_configure("loss", foreground="#AC2335")
        scroll = ttk.Scrollbar(frame, command=self.tree.yview)
        across = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scroll.set, xscrollcommand=across.set)
        across.pack(side="bottom", fill="x")
        scroll.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", lambda e: self.edit() if self.tree.identify_row(e.y) else None)
        ttk.Label(body, text="매출은 작업월 기준 거래명세서 공급가액입니다. 입금액과 부가세는 포함하지 않습니다. "
                  "원가는 실제 부담한 월 합계를 입력하세요. 누락이 있으면 해당 합계의 손익을 표시하지 않습니다.",
                  wraplength=1000).pack(anchor="w", pady=(10, 3))
        self.rows = []
        self.names = []
        self.undated = 0
        self.refresh()

    def refresh(self):
        try:
            store = load_client_contract_store(self.profile, strict=True)
            rows, undated = analyze(self.app.daily_usage_df, store, *self.filters)
        except (ValueError, OSError) as exc:
            self.rows = []
            self.render()
            self.add_button.configure(state="disabled")
            self.notice.configure(text=f"조회 실패 · {exc}")
            return
        self.add_button.configure(state="normal")
        self.rows, self.undated = rows, undated
        self.names = sorted({r["company"] for r in rows if r["company"]} |
                            {c["name"] for c in store["clients"] if c.get("name")})
        self.render()

    def render(self):
        self.tree.delete(*self.tree.get_children())
        mode = self.mode.get()
        self.edit_button.configure(state="normal" if mode == "상세" else "disabled")
        total = summarize(self.rows)
        if not total:
            self.summary.configure(text="선택한 범위에 매출 및 원가 기록이 없습니다.")
        else:
            t = total[0]
            self.summary.configure(text=f"매출 {t['sales']:,}    총원가 {_money(t['expense'])}    "
                                   f"손익 {_money(t['profit'])}    이익률 {_margin(t['margin'])}")
        self.notice.configure(text=f"원가 미입력 {sum(r['missing'] for r in self.rows)}건    "
                              f"날짜 미상으로 제외 {self.undated}행 (전체 기간)    ·    원가 입력은 상세 행을 더블클릭하세요.")
        if mode == "상세":
            entries = [(r["period"], r["company"] or "시공사 미지정", summarize([r])[0]) for r in self.rows]
        elif mode == "월별":
            entries = [(r["label"], "합계", r) for r in summarize(self.rows, "period")]
        else:
            entries = [("합계", r["label"] or "시공사 미지정", r) for r in summarize(self.rows, "company")]
        for i, (period, name, row) in enumerate(entries):
            missing = row["missing"]
            tag = "missing" if missing else "loss" if row["profit"] < 0 else "ok"
            state = f"원가 미입력 {missing}건" if missing else "적자" if tag == "loss" else "입력 완료"
            self.tree.insert("", "end", iid=str(i), tags=(tag,), values=(
                period, name, _money(row["sales"]), *(_money((row["cost"] or {}).get(k)) for k in COSTS),
                _money(row["expense"]), _money(row["profit"]), _margin(row["margin"]), state))

    def edit(self, new=False):
        year, month, company = self.filters
        previous = None
        if new:
            today = date.today()
            period = f"{today.year if year == '전체' else int(year):04d}-{today.month if month == '전체' else int(month):02d}"
            company = "" if company == "전체" else company
        else:
            if self.mode.get() != "상세":
                return
            if not self.tree.selection():
                return messagebox.showinfo("원가 입력", "상세 행을 선택하세요.", parent=self)
            row = self.rows[int(self.tree.selection()[0])]
            period, company, previous = row["period"], row["company"], row["cost"]
            if not company:
                return messagebox.showwarning("시공사 미지정", "일일기록에서 시공사명을 먼저 확인하세요.", parent=self)
        form = tk.Toplevel(self)
        form.title("업체별 월 원가")
        form.transient(self)
        panel = ttk.Frame(form, padding=14)
        panel.pack()
        widgets = {}
        for i, key in enumerate(("작업월", "시공사", *COSTS, "메모")):
            ttk.Label(panel, text=key).grid(row=i, column=0, sticky="w", padx=6, pady=5)
            w = ttk.Combobox(panel, values=self.names, width=33) if key == "시공사" else ttk.Entry(panel, width=35)
            initial = {"작업월": period, "시공사": company, "메모": (previous or {}).get("memo", "")}
            w.insert(0, initial.get(key, (previous or {}).get(key, "")))
            if not new and i < 2:
                w.configure(state="readonly" if i == 0 else "disabled")
            w.grid(row=i, column=1, sticky="ew")
            widgets[key] = w
        ttk.Label(panel, text="작업월은 YYYY-MM 형식입니다. 시간외수당은 인건비에 포함하고\n지출이 없는 항목은 0을 입력하세요. 기존 금액은 월 합계로 교체됩니다.").grid(
            row=7, columnspan=2, pady=10)

        def submit(clear=False):
            target = widgets["작업월"].get().strip()
            name = widgets["시공사"].get().strip()
            try:
                if not name or name == "전체" or not re.fullmatch(r"[0-9]{4}-(0[1-9]|1[0-2])", target):
                    raise ValueError("작업월과 시공사를 확인하세요.")
                if ((year != "전체" and int(target[:4]) != int(year))
                        or (month != "전체" and int(target[5:]) != int(month))
                        or (self.filters[2] != "전체" and name != self.filters[2])):
                    raise ValueError("현재 조회 범위 안에서 입력하세요.")
                if new and any(r["company"] == name and r["period"] == target and r["cost"] for r in self.rows):
                    raise ValueError("이미 원가가 있습니다. 상세 행에서 수정하세요.")
                if clear and not messagebox.askyesno("원가 초기화", f"{target} {name}의 원가와 메모를 지울까요?",
                                                     parent=form, default="no"):
                    return
                values = None if clear else {k: widgets[k].get() for k in COSTS}
                save_cost(self.profile, target, name, values, widgets["메모"].get(), previous)
            except (ValueError, OSError) as exc:
                return messagebox.showerror("원가 저장 오류", str(exc), parent=form)
            form.destroy()
            self.refresh()

        if previous:
            ttk.Button(panel, text="원가 초기화", command=lambda: submit(True)).grid(row=8, column=0)
        ttk.Button(panel, text="저장", command=submit, style="Primary.TButton").grid(row=8, column=1, sticky="e")
        form.bind("<Escape>", lambda e: form.destroy())
        form.grab_set()
        widgets["시공사" if new else "인건비"].focus_set()
