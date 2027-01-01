"""SMB dashboard launched from monthly usage."""
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services import smb_budget
from site_apps.central.src.services.smb_dashboard import dashboard
from site_apps.central.src.views.smb_monthly_review import open_review
from site_apps.central.src.views.smb_profit import open_profit
from site_apps.central.src.views.smb_receivables import open_ledger


def amount(value):
    return "—" if value is None else f"{value:,}"


def open_dashboard(app):
    if app.site_profile.site_type != "smb_general":
        return
    current = getattr(app, "_smb_dashboard", None)
    if current is not None and current.winfo_exists():
        current.refresh()
        current.deiconify()
        current.lift()
        return current
    app._smb_dashboard = Dashboard(app)
    return app._smb_dashboard


def table(parent, columns):
    parent.rowconfigure(0, weight=1)
    parent.columnconfigure(0, weight=1)
    tree = ttk.Treeview(parent, columns=[name for name, _ in columns], show="headings", height=4)
    for i, (name, width) in enumerate(columns):
        tree.heading(name, text=name)
        tree.column(name, width=width, minwidth=width, anchor="w" if i == 0 else "e")
    tree.tag_configure("loss", foreground="#A42A35")
    tree.tag_configure("missing", foreground="#96551A")
    y = ttk.Scrollbar(parent, command=tree.yview)
    x = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
    tree.grid(row=0, column=0, sticky="nsew")
    y.grid(row=0, column=1, sticky="ns")
    x.grid(row=1, column=0, sticky="ew")
    return tree


class Dashboard(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.title("중소업체 업무 대시보드")
        self.transient(app.root)
        self.geometry(f"{min(1360, self.winfo_screenwidth()-70)}x{min(790, self.winfo_screenheight()-90)}")
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        bar = ttk.Frame(body)
        bar.pack(fill="x", pady=(0, 8))
        self.scope = ttk.Label(bar, font=("맑은 고딕", 11, "bold"))
        self.scope.pack(side="left")
        ttk.Button(bar, text="새로고침", command=self.refresh).pack(side="right")
        self.include_estimated = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            bar,
            text="미확정 원가 자동산출 포함",
            variable=self.include_estimated,
            command=self.refresh,
        ).pack(side="right", padx=(0, 10))
        self.time = ttk.Label(bar)
        self.time.pack(side="right", padx=8)
        strip = ttk.Frame(body)
        strip.pack(fill="x")
        self.cards = {}
        for i, label in enumerate(("매출", "총원가", "손익", "이익률", "현재 미수금")):
            strip.columnconfigure(i, weight=1, uniform="card")
            box = tk.Frame(strip, bg="#E9F2F8" if i < 4 else "#FFF1DC", padx=10, pady=6)
            box.grid(row=0, column=i, sticky="ew", padx=3)
            tk.Label(box, text=label, bg=box["bg"], fg="#374D61").pack(anchor="w")
            self.cards[label] = tk.Label(box, bg=box["bg"], fg="#134F79", font=("맑은 고딕", 13, "bold"))
            self.cards[label].pack(anchor="e")
        self.alert = ttk.Label(body, foreground="#924508", wraplength=max(600, self.winfo_screenwidth()-160))
        self.alert.pack(anchor="w", pady=7)
        grid = ttk.Frame(body)
        grid.pack(expand=True, fill="both")
        grid.columnconfigure(0, weight=3, uniform="col")
        grid.columnconfigure(1, weight=2, uniform="col")
        for i in (0, 1):
            grid.rowconfigure(i, weight=1, uniform="line")
        self.tables = []
        self._unconfirmed_items = []
        financial = [("매출", 105), ("원가", 105), ("손익", 105), ("이익률", 75), ("원가 상태", 115)]
        for i, (title, columns) in enumerate((
            ("업체별 손익", [("시공사", 130), *financial]),
            ("검사실적 · 단위별 합계", [("검사방법", 115), ("단위", 90), ("검사량", 120)]),
            ("월별 손익", [("작업월", 95), *financial]),
            ("미수 거래처 · 전체 기간", [("거래처", 130), ("청구", 100), ("입금", 100), ("미수금", 105)]),
        )):
            panel = ttk.LabelFrame(grid, text=title, padding=5)
            panel.grid(row=i//2, column=i%2, sticky="nsew", padx=3, pady=3)
            self.tables.append(table(panel, columns))
        self.tables[0].bind("<Double-1>", lambda e: self.open_budget() if self.tables[0].identify_row(e.y) else None)
        self.tables[3].bind("<Double-1>", lambda e: self.ledger() if self.tables[3].identify_row(e.y) else None)
        footer = ttk.Frame(body)
        footer.pack(fill="x", pady=(7, 0))
        self.btn_confirm_all = ttk.Button(
            footer, text="✅ 미확정 원가 일괄 확정", command=self.confirm_all_unconfirmed, style="Primary.TButton"
        )
        self.btn_confirm_all.pack(side="right", padx=3)
        for title, command in (
            ("청구·수금 관리", self.ledger),
            ("공사실행예산서 열기", self.open_budget),
            ("업체별 손익 분석", lambda: self.detail(open_profit)),
            ("월 마감 점검", lambda: self.detail(open_review)),
        ):
            ttk.Button(footer, text=title, command=command).pack(side="right", padx=3)
        ttk.Label(footer, text="매출은 작업월 공급가액입니다. 미확정 시공사는 공사실행예산서 기준으로 자동 산출해 표시합니다.\n"
                  "업체별 손익 행을 더블클릭하면 공사실행예산서로 이동해 세부 조정·확정할 수 있습니다.").pack(side="left")
        self.bind("<F5>", lambda event: self.refresh())
        self.bind("<Escape>", lambda event: self.destroy())
        self.refresh()

    def filters(self):
        return tuple(w.get().strip() or "전체" for w in (
            self.app.cb_filter_year, self.app.cb_filter_month, self.app.cb_filter_site_monthly))

    def detail(self, opener):
        if self.filters() != self.selection:
            self.refresh()
        return opener(self.app)

    def ledger(self):
        if self.filters() != self.selection:
            self.refresh()
        selected = self.tables[3].selection()
        cid = selected[0] if selected else self.matches[0] if len(self.matches) == 1 else None
        return open_ledger(self, self.app.site_profile, cid)

    def open_budget(self):
        if self.filters() != self.selection:
            self.refresh()
        y, m, filter_co = self.selection
        company = ""
        sel_co = self.tables[0].selection()
        if sel_co:
            vals = self.tables[0].item(sel_co[0], "values")
            if vals:
                company = str(vals[0]).strip()
        elif filter_co != "전체":
            company = filter_co
        else:
            children = self.tables[0].get_children()
            if children:
                vals = self.tables[0].item(children[0], "values")
                if vals:
                    company = str(vals[0]).strip()
        period = None
        sel_mo = self.tables[2].selection()
        if sel_mo:
            vals = self.tables[2].item(sel_mo[0], "values")
            if vals:
                period = str(vals[0]).strip()
        elif y != "전체" and m != "전체":
            try:
                period = f"{int(y):04d}-{int(m):02d}"
            except ValueError:
                period = None
        else:
            m_children = self.tables[2].get_children()
            if m_children:
                vals = self.tables[2].item(m_children[-1], "values")
                if vals:
                    period = str(vals[0]).strip()
        if hasattr(self.app, "open_smb_budget_for_company"):
            self.app.open_smb_budget_for_company(company, period=period, auto_fill=True)

    def confirm_all_unconfirmed(self):
        items = list(getattr(self, "_unconfirmed_items", []) or [])
        if not items:
            messagebox.showinfo("원가 확정", "현재 조회 범위에는 미확정 시공사가 없습니다.", parent=self)
            return
        lines = [
            f"- [{it['period']}] {it['company']}: 총원가 {it['actual']['cost']:,}원 / 영업이익 {it['actual']['profit']:,}원"
            for it in items
        ]
        msg = (
            f"미확정 원가 {len(items)}건을 공사실행예산서 산출 기준으로 일괄 확정하시겠습니까?\n"
            f"(확정 후에도 공사실행예산서 또는 손익 분석에서 언제든 수정할 수 있습니다.)\n\n"
            + "\n".join(lines[:15])
            + ("\n..." if len(lines) > 15 else "")
        )
        if not messagebox.askyesno("미확정 원가 일괄 확정", msg, parent=self):
            return
        try:
            for it in items:
                smb_budget.confirm_monthly_cost(
                    self.app.site_profile,
                    it["period"],
                    it["company"],
                    it["actual"],
                    it["vehicle"],
                    memo=f"대시보드 일괄 확정 ({it['labor_mode']})",
                )
        except Exception as exc:
            messagebox.showerror("일괄 확정 실패", str(exc), parent=self)
            return
        self.refresh()
        profit_win = getattr(self.app, "_smb_profit_window", None)
        if profit_win is not None:
            try:
                if profit_win.winfo_exists():
                    profit_win.refresh()
            except Exception:
                pass
        try:
            from site_apps.central.src.views.budget_view import refresh_smb_confirm_status_impl
            refresh_smb_confirm_status_impl(self.app)
        except Exception:
            pass
        messagebox.showinfo("일괄 확정 완료", f"{len(items)}건의 월 원가를 확정했습니다.", parent=self)

    def refresh(self):
        self.matches = []
        self._unconfirmed_items = []
        self.selection = self.filters()
        y, m, company = self.selection
        self.scope.configure(text=f"연도 {y}   /   월 {m}   /   {company}   ·   전체 검사방법 및 자재   (원)")
        self.time.configure(text="")
        for tree in self.tables:
            tree.delete(*tree.get_children())
        for card in self.cards.values():
            card.configure(text="—", fg="#134F79")
        try:
            info = dashboard(self.app.daily_usage_df, self.app.site_profile, *self.selection)
        except (OSError, ValueError) as exc:
            self.alert.configure(text=f"조회 실패 · {exc}")
            return
        self.time.configure(text=datetime.now().strftime("%H:%M:%S 기준"))
        self.matches = info["matches"]
        include_est = bool(self.include_estimated.get())
        labor_mode = (
            self.app.smb_labor_mode.get().strip()
            if hasattr(self.app, "smb_labor_mode")
            else smb_budget.MODES[0]
        )
        base_salaries = (
            self.app.get_base_salaries()
            if hasattr(self.app, "get_base_salaries")
            else None
        )
        profit_view = None
        if not info["profit_error"]:
            try:
                profit_view = smb_budget.build_dashboard_profit_view(
                    self.app.daily_usage_df,
                    self.app.site_profile,
                    *self.selection,
                    include_estimated=include_est,
                    labor_mode=labor_mode,
                    materials_df=getattr(self.app, "materials_df", None),
                    base_salaries=base_salaries,
                    vehicles=getattr(self.app, "vehicles", None),
                )
            except Exception:
                profit_view = None

        total = profit_view["total"] if profit_view is not None else info["total"]
        companies_rows = profit_view["companies"] if profit_view is not None else info["companies"]
        months_rows = profit_view["months"] if profit_view is not None else info["months"]
        self._unconfirmed_items = profit_view["unconfirmed_items"] if profit_view is not None else []
        if hasattr(self, "btn_confirm_all"):
            self.btn_confirm_all.configure(state="normal" if self._unconfirmed_items else "disabled")

        review = info["review"]
        notes = [f"마감 점검 {review['checked']:,}건 중 확인 {len(review['issues'])-review['undated']:,}건",
                 f"날짜 미상 제외 {info['undated']:,}행"]
        if total:
            for title, key in (("매출", "sales"), ("총원가", "expense"), ("손익", "profit")):
                self.cards[title].configure(text=amount(total[key]))
            unconf = total.get("unconfirmed", total.get("missing", 0))
            if total["missing"]:
                notes.append(f"원가 미입력 {total['missing']}건 · 합계 손익 보류")
            elif unconf:
                notes.append(f"미확정 {unconf}건 (실행예산 자동산출 표시 중)")
            if total["margin"] is not None:
                self.cards["이익률"].configure(text=f"{total['margin']:.1f}%")
            if total["profit"] is not None and total["profit"] < 0:
                for title in ("손익", "이익률"):
                    self.cards[title].configure(fg="#A42A35")
        else:
            notes.append(info["profit_error"] or "해당 기간 매출·원가 없음")
        self.cards["현재 미수금"].configure(text=amount(info["unpaid"]), fg="#914B12")
        if company != "전체" and len(self.matches) != 1:
            notes.append("거래처명 미연결" if not self.matches else f"동일명 거래처 {len(self.matches)}곳 합산")
        if info["unpaid"] is None and (company == "전체" or self.matches):
            self.cards["현재 미수금"].configure(text="청구 내역 없음")
            notes.append("등록된 청구가 없어 미수금 미산정")
        elif info["unpaid"] == 0:
            notes.append("등록 청구 전액 수금")
        self.alert.configure(text="    ·    ".join(notes))
        for tree, rows in ((self.tables[0], companies_rows), (self.tables[2], months_rows)):
            for r in rows:
                unconf = r.get("unconfirmed", r.get("missing", 0))
                if r["missing"]:
                    tag = "missing"
                    status_txt = f"미입력 {r['missing']}건"
                elif unconf:
                    tag = "loss" if (r["profit"] is not None and r["profit"] < 0) else "missing"
                    status_txt = f"미확정 {unconf}건(자동)"
                else:
                    tag = "loss" if (r["profit"] is not None and r["profit"] < 0) else "ok"
                    status_txt = "확정"
                tree.insert("", "end", tags=(tag,), values=(
                    r["label"] or "시공사 미지정", amount(r["sales"]), amount(r["expense"]),
                    amount(r["profit"]), "—" if r["margin"] is None else f"{r['margin']:.1f}%",
                    status_txt))
        for (method, unit), qty in info["quantities"]:
            self.tables[1].insert("", "end", values=(method, unit, f"{qty:,.6f}".rstrip("0").rstrip(".")))
        for cid, name, billed, paid, unpaid in info["outstanding"]:
            self.tables[3].insert("", "end", iid=cid, values=(name, amount(billed), amount(paid), amount(unpaid)))
