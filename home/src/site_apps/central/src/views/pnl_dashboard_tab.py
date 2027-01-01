"""Daily & monthly P&L (일일 기성 vs 투입원가 손익) dashboard tab for Central site."""

from __future__ import annotations

import json
from pathlib import Path
import tkinter as tk
from tkinter import ttk

from site_apps.central.src.data_sync import get_history_path
from site_apps.central.src.reference_data import get_expected_quantities
from site_apps.central.src.runtime_config import resolve_runtime_config
from site_apps.central.src.services.pnl_dashboard_service import build_pnl_report


def load_dashboard_sources(app, *, strict=False):
    history = {}
    history_path = None
    try:
        history_path = get_history_path()
        if history_path and Path(history_path).exists():
            history = json.loads(Path(history_path).read_text(encoding="utf-8"))
    except Exception:
        if strict:
            raise
        history = {}

    default_cfg_path = Path(__file__).resolve().parent.parent / "config.json"
    cfg_path = Path(resolve_runtime_config("config.json", str(default_cfg_path)))
    billing_cfg = {}
    if cfg_path.exists():
        try:
            billing_cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
        except Exception:
            if strict:
                raise
            billing_cfg = {}
    if not billing_cfg:
        try:
            from site_apps.central.src.ndt_billing_tab import DEFAULT_CONFIG
            billing_cfg = DEFAULT_CONFIG
        except Exception:
            billing_cfg = {}

    daily_df = getattr(app, "daily_usage_df", None) if app is not None else None
    mat_df = getattr(app, "materials_df", None) if app is not None else None
    budget_df = getattr(app, "budget_df", None) if app is not None else None
    settings_df = getattr(app, "settings_df", None) if app is not None else None
    vehicles = getattr(app, "vehicles", None) if app is not None else None
    salaries = (
        app.get_base_salaries()
        if (app is not None and hasattr(app, "get_base_salaries"))
        else None
    )
    expected_qty = get_expected_quantities(history_path=history_path)
    return history, daily_df, mat_df, budget_df, settings_df, vehicles, billing_cfg, salaries, expected_qty


def _margin_text(value):
    return "산정 불가" if value is None else f"{value:.1f}%"


class PnLDashboardTab(ttk.Frame):
    """Interactive P&L and contract quota alert dashboard."""

    def __init__(self, parent, *, main_app=None, **kwargs):
        super().__init__(parent, **kwargs)
        self.main_app = main_app
        self.month_var = tk.StringVar(value="전체")
        self.include_indirect_var = tk.BooleanVar(value=False)
        self.include_unlogged_var = tk.BooleanVar(value=False)
        self.only_alerts_var = tk.BooleanVar(value=False)
        self.only_excess_var = tk.BooleanVar(value=False)
        self._initial_month_set = False
        self._rows_by_iid: dict[str, dict] = {}

        self._build_ui()
        self.refresh_dashboard()
        self.bind("<Map>", lambda _e: self.after_idle(self.refresh_dashboard))

    def _build_ui(self):
        # 1. Top Control Bar
        from site_apps.central.src.views.desktop_theme import toolbar_groups
        header = ttk.Frame(self, padding=(12, 8, 12, 4))
        header.pack(fill="x")
        tools = ttk.Frame(header)
        tools.pack(fill='x')
        ctrl, options = toolbar_groups(tools)

        ttk.Label(
            ctrl,
            text="일일 기성·투입원가 손익",
            font=("맑은 고딕", 12, "bold"),
        ).pack(side="left", padx=(0, 14))

        ttk.Label(ctrl, text="조회 기간:").pack(side="left", padx=(0, 4))
        self.cb_month = ttk.Combobox(
            ctrl, textvariable=self.month_var, width=10, state="readonly", values=["전체"]
        )
        self.cb_month.pack(side="left", padx=(0, 8))
        self.cb_month.bind("<<ComboboxSelected>>", lambda _e: self.refresh_dashboard())

        ttk.Button(
            ctrl, text="새로고침", command=self.refresh_dashboard, style="Primary.TButton"
        ).pack(side="left", padx=(0, 10))
        from site_apps.central.src.views.pnl_review import open_pnl_review
        ttk.Button(ctrl, text="손익·예산 분석", style="Info.TButton", command=lambda: open_pnl_review(self)).pack(side="left", padx=(0, 8))

        ttk.Checkbutton(
            options,
            text="본사 간접비(17%) 포함",
            variable=self.include_indirect_var,
            command=self.refresh_dashboard,
        ).pack(side="left", padx=(0, 8))

        self._chk_unlogged = ttk.Checkbutton(
            options,
            text="감독일보 미작성일(기성 0원) 표시",
            variable=self.include_unlogged_var,
            command=self.refresh_dashboard,
        )
        self._chk_unlogged.pack(side="left", padx=(0, 10))

        self.source_text = tk.StringVar()
        ttk.Label(
            header,
            textvariable=self.source_text,
            foreground="#64748b",
            font=("맑은 고딕", 9),
        ).pack(anchor='e')

        # 2. 4 KPI Summary Cards
        kpi_bar = tk.Frame(
            self,
            background="#ffffff",
            highlightthickness=1,
            highlightbackground="#cbd5e1",
        )
        kpi_bar.pack(fill="x", padx=12, pady=(4, 8))

        card_specs = (
            ("예상 기성액 (감독일보 공급가액)", "rev", "#1d4ed8"),
            ("총 투입원가 (직접원가)", "cost", "#334155"),
            ("순손익 (기성 - 원가)", "profit", "#059669"),
            ("이익률 · 최근일 손익", "margin", "#059669"),
        )
        self._kpi_title_labels: dict[str, tk.Label] = {}
        self._kpi_val_labels: dict[str, tk.Label] = {}
        self._kpi_sub_labels: dict[str, tk.Label] = {}

        for idx, (title, key, color) in enumerate(card_specs):
            if idx > 0:
                tk.Frame(kpi_bar, width=1, background="#e2e8f0").pack(
                    side="left", fill="y", pady=10
                )
            card = tk.Frame(kpi_bar, background="#ffffff", padx=12, pady=8)
            card.pack(side="left", fill="both", expand=True)

            title_lbl = tk.Label(
                card,
                text=title,
                font=("맑은 고딕", 9),
                background="#ffffff",
                foreground="#64748b",
            )
            title_lbl.pack(anchor="w")
            val_lbl = tk.Label(
                card,
                text="0원",
                font=("맑은 고딕", 14, "bold"),
                background="#ffffff",
                foreground=color,
            )
            val_lbl.pack(anchor="w", pady=(2, 2))
            sub_lbl = tk.Label(
                card,
                text="-",
                font=("맑은 고딕", 8),
                background="#ffffff",
                foreground="#64748b",
            )
            sub_lbl.pack(anchor="w")
            self._kpi_title_labels[key] = title_lbl
            self._kpi_val_labels[key] = val_lbl
            self._kpi_sub_labels[key] = sub_lbl
            if key == "profit":
                sub_lbl.configure(cursor="hand2")
                sub_lbl.bind("<Button-1>", self._show_unlogged_costs)

        # 3. Split PanedWindow: Daily P&L Table (top) + Quota Alerts Table (bottom)
        paned = ttk.PanedWindow(self, orient="vertical")
        paned.pack(fill="both", expand=True, padx=12, pady=(0, 10))

        # --- Upper Pane: Daily P&L ---
        top_pane = ttk.LabelFrame(
            paned, text="📅 일자별 기성 vs 투입원가 손익 내역 (적자일 빨간색 표시)", padding=6
        )
        paned.add(top_pane, weight=3)

        self._detail_var = tk.StringVar(
            value="행 클릭 시 자재·현장경비·감가상각(Se-75 포함) 세부 내역을 표시합니다."
        )
        ttk.Label(
            top_pane,
            textvariable=self._detail_var,
            foreground="#475569",
            font=("맑은 고딕", 8),
        ).pack(fill="x", pady=(0, 4))

        pnl_cols = (
            "date", "source", "workers", "revenue",
            "reg_labor", "ot_cost", "mat_cost", "exp_cost", "dep_cost",
            "indirect", "total_cost", "profit", "margin",
        )
        tree_wrap = ttk.Frame(top_pane)
        tree_wrap.pack(fill="both", expand=True)

        self.pnl_tree = ttk.Treeview(
            tree_wrap, columns=pnl_cols, show="headings", selectmode="browse", height=11
        )
        headings = (
            ("date", "날짜", 92, "center"),
            ("source", "수량기준", 80, "center"),
            ("workers", "투입인원", 65, "center"),
            ("revenue", "예상 기성액", 110, "e"),
            ("reg_labor", "정시 인건비", 100, "e"),
            ("ot_cost", "OT 수당", 88, "e"),
            ("mat_cost", "자재 원가", 90, "e"),
            ("exp_cost", "현장·보험경비", 105, "e"),
            ("dep_cost", "감가상각비", 95, "e"),
            ("indirect", "본사 간접비", 100, "e"),
            ("total_cost", "총 투입원가", 115, "e"),
            ("profit", "당일 순손익", 110, "e"),
            ("margin", "이익률", 75, "e"),
        )
        for cid, text, width, anchor in headings:
            self.pnl_tree.heading(cid, text=text)
            self.pnl_tree.column(cid, width=width, anchor=anchor)
        self._setup_columns(self.pnl_tree, "pnl_col_widths")

        self.pnl_tree.tag_configure("deficit", background="#ffe4e6", foreground="#9f1239")
        self.pnl_tree.tag_configure("unlogged", background="#fef9c3", foreground="#854d0e")
        self.pnl_tree.tag_configure("even", background="#f8fafc", foreground="#0f172a")
        self.pnl_tree.tag_configure("odd", background="#ffffff", foreground="#0f172a")
        self.pnl_tree.bind("<<TreeviewSelect>>", self._on_select_daily_row)
        self.pnl_tree.bind("<Double-1>", self._show_daily_costs)

        pnl_scroll = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.pnl_tree.yview)
        self.pnl_tree.configure(yscrollcommand=pnl_scroll.set)
        self.pnl_tree.pack(side="left", fill="both", expand=True)
        pnl_scroll.pack(side="right", fill="y")

        # --- Lower Pane: Quota Exhaustion Alerts ---
        bot_pane = ttk.LabelFrame(
            paned, text="계약 예상량 소진 및 초과분 기성액 (현재 등록된 계약 예상량 기준 · 조회 기간 기성에 포함)", padding=6
        )
        paned.add(bot_pane, weight=2)

        bot_bar = ttk.Frame(bot_pane)
        bot_bar.pack(fill="x", pady=(0, 4))
        self._quota_summary_var = tk.StringVar(value="")
        ttk.Label(
            bot_bar, textvariable=self._quota_summary_var, foreground="#334155", font=("맑은 고딕", 9, "bold")
        ).pack(side="left")
        ttk.Checkbutton(
            bot_bar,
            text="경보 항목(80% 이상 소진/초과)만 보기",
            variable=self.only_alerts_var,
            command=self._toggle_quota_filter,
        ).pack(side="right")
        self.excess_filter_text = tk.StringVar(value="누적 초과분만 보기")
        ttk.Checkbutton(
            bot_bar, textvariable=self.excess_filter_text, variable=self.only_excess_var,
            command=lambda: self._toggle_quota_filter(excess=True),
        ).pack(side="right")

        ttk.Label(bot_bar, text="초과 행 더블클릭 · 날짜별 내역", foreground="#475569").pack(side="left", padx=12)
        q_cols = ("badge", "method", "spec", "expected", "cumulative", "remaining", "rate", "excess", "amount")
        self.quota_tree = ttk.Treeview(
            bot_pane, columns=q_cols, show="headings", selectmode="browse", height=7
        )
        q_headings = (
            ("badge", "상태", 120, "center"),
            ("method", "검사방법", 85, "center"),
            ("spec", "규격", 160, "center"),
            ("expected", "계약 예상량", 110, "e"),
            ("cumulative", "누적 작업량", 115, "e"),
            ("remaining", "잔여 물량", 115, "e"),
            ("rate", "소진율(%)", 100, "e"),
            ("excess", "누적 계약 초과량", 140, "center"),
            ("amount", "누적 초과분 기성액(원)", 180, "center"),
        )
        for cid, text, width, anchor in q_headings:
            self.quota_tree.heading(cid, text=text)
            self.quota_tree.column(cid, width=width, anchor=anchor)
        self._setup_columns(self.quota_tree, "quota_col_widths")

        self.quota_tree.tag_configure("overrun", background="#dbeafe", foreground="#1e40af")
        self.quota_tree.tag_configure("missing_rate", background="#fee2e2", foreground="#991b1b")
        self.quota_tree.tag_configure("warning", background="#fef3c7", foreground="#92400e")
        self.quota_tree.tag_configure("subtotal", font=("맑은 고딕", 9, "bold"), background="#f1f5f9")
        self.quota_tree.tag_configure("normal", background="#ffffff", foreground="#1e293b")

        q_scroll = ttk.Scrollbar(bot_pane, orient="vertical", command=self.quota_tree.yview)
        self.quota_tree.configure(yscrollcommand=q_scroll.set)
        self.quota_tree.pack(side="left", fill="both", expand=True)
        self.quota_tree.bind("<Double-1>", self._show_overrun)
        q_scroll.pack(side="right", fill="y")

        self._cached_quota_alerts: list[dict] = []

    # ------------------------------------------------------------------
    # Data Loading & Rendering
    # ------------------------------------------------------------------
    def _load_sources(self):
        return load_dashboard_sources(self.main_app)

    def refresh_dashboard(self):
        (
            history,
            daily_df,
            mat_df,
            budget_df,
            settings_df,
            vehicles,
            billing_cfg,
            salaries,
            expected_qty,
        ) = self._load_sources()

        include_indirect = bool(self.include_indirect_var.get())
        include_unlogged = bool(self.include_unlogged_var.get())
        selected_ym = self.month_var.get() or "전체"
        report = build_pnl_report(
            history=history,
            daily_usage_df=daily_df,
            materials_df=mat_df,
            billing_config=billing_cfg,
            base_salaries=salaries,
            expected_quantities=expected_qty,
            budget_df=budget_df,
            settings_df=settings_df,
            vehicles=vehicles,
            include_indirect=include_indirect,
            include_unlogged_days=include_unlogged,
            target_ym=selected_ym,
        )

        months = ["전체"] + report["available_months"]
        if selected_ym not in months:
            selected_ym = "전체"
            self.month_var.set("전체")
        self.cb_month["values"] = months

        if not self._initial_month_set and report["available_months"]:
            self._initial_month_set = True
            latest_ym = report["available_months"][0]
            self.month_var.set(latest_ym)
            report = build_pnl_report(
                history=history,
                daily_usage_df=daily_df,
                materials_df=mat_df,
                billing_config=billing_cfg,
                base_salaries=salaries,
                expected_quantities=expected_qty,
                budget_df=budget_df,
                settings_df=settings_df,
                vehicles=vehicles,
                include_indirect=include_indirect,
                include_unlogged_days=include_unlogged,
                target_ym=latest_ym,
            )

        self._kpi_title_labels["cost"].configure(
            text="총 투입원가 (본사 간접비 17% 포함)" if include_indirect else "총 투입원가 (직접원가)"
        )
        self.pnl_tree.heading(
            "total_cost",
            text="총원가(간접포함)" if include_indirect else "총 투입원가",
        )
        self._unlogged_rows = report["unlogged_rows"]
        self._unlogged_included = include_unlogged
        db = getattr(self.main_app, "db_path", None)
        local = Path(__file__).resolve().parents[2] / "data"
        source = "재고 경로 미확인" if not db else (
            "로컬 재고" if Path(db).resolve().parent == local else f"재고 {Path(db).anchor}"
        )
        self.source_text.set(f"{source} · 최근 작업일 {report['latest_activity']}  |  기성: 감독일보 · 원가: 일일일보 + 실행예산")
        self.pnl_tree.configure(displaycolumns=[
            col for col in self.pnl_tree["columns"] if col != "indirect" or report["summary"]["include_indirect"]
        ])
        self._render_kpis(report["summary"], report["daily_rows"])
        self._render_daily_rows(report["daily_rows"])
        self._cached_quota_alerts = report["quota_alerts"]
        self._render_quota_rows()

    def _render_kpis(self, summary: dict, rows: list[dict]):
        rev = summary["revenue"]
        cost = summary["total_cost"]
        profit = summary["profit"]
        margin = summary["margin_pct"]
        labor_sum = summary["regular_labor"] + summary["ot_cost"]
        unlogged_cnt = int(summary.get("unlogged_day_count", 0))

        self._kpi_val_labels["rev"].configure(text=f"{rev:,}원")
        if unlogged_cnt > 0 and not summary.get("include_unlogged_days"):
            rev_sub = f"감독일보 확정 {summary['work_days']}일 (미작성 일일기록 {unlogged_cnt}일 제외)"
        elif unlogged_cnt > 0:
            rev_sub = f"표시 {summary['work_days']}일 (감독일보 미작성 {unlogged_cnt}일은 기성 0원)"
        else:
            rev_sub = f"감독일보 확정 {summary['work_days']}일 기준 (부가세 별도)"
        pending = sum(bool(r.get("pricing_issues")) for r in rows)
        if pending:
            rev_sub = f"기성 확인 필요 {pending}일 포함 · 부가세 별도"
        excess = summary["overrun_revenue"]
        share = f"{excess / rev:.1%}" if rev > 0 else "비중 산정 불가"
        self._kpi_sub_labels["rev"].configure(
            text=rev_sub + f"\n이 중 계약 예상량 초과분 {excess:,}원 ({share})"
        )

        self._kpi_val_labels["cost"].configure(text=f"{cost:,}원")
        if summary.get("include_indirect"):
            self._kpi_sub_labels["cost"].configure(
                text=(
                    f"직접 {summary['direct_cost']:,} (경비 {summary['expense_cost']:,}·"
                    f"감가 {summary['depreciation_cost']:,}) + 간접17% {summary['indirect_cost']:,}"
                )
            )
        else:
            self._kpi_sub_labels["cost"].configure(
                text=(
                    f"인건비 {labor_sum:,} · 자재 {summary['material_cost']:,} · "
                    f"경비(보험) {summary['expense_cost']:,} · 감가 {summary['depreciation_cost']:,}"
                )
            )

        p_color = "#059669" if profit >= 0 else "#dc2626"
        sign = "+" if profit > 0 else ""
        settled_days = summary["settled_days"]
        provisional_days = len(rows) - settled_days
        self._kpi_title_labels["profit"].configure(text="합산 손익" if provisional_days else "순손익")
        self._kpi_val_labels["profit"].configure(text=f"{sign}{profit:,}원", foreground=p_color)
        profit_sub = (
            f"확정 {settled_days}일 {summary['settled_profit']:,}원  |  "
            f"잠정 {provisional_days}일 {summary['provisional_profit']:,}원"
        )
        disp_unlogged = summary["displayed_unlogged_days"]
        if disp_unlogged:
            profit_sub += f"\n미작성 {disp_unlogged}일 원가 {summary['unlogged_cost']:,}원 포함 · 상세 보기"
        elif unlogged_cnt:
            profit_sub += f"\n미작성 {unlogged_cnt}일 원가 {summary['unlogged_cost']:,}원 제외 · 상세 보기"
        profit_sub += "\n확정 기준 · 감독일보 작성 및 단가 확인 완료"
        self._kpi_sub_labels["profit"].configure(text=profit_sub, justify="left")

        self._kpi_title_labels["margin"].configure(text="합산 이익률 · 최근일 손익" if provisional_days else "이익률 · 최근일 손익")
        self._kpi_val_labels["margin"].configure(text=_margin_text(margin), foreground=p_color)
        confirmed_rows = [r for r in rows if r.get("is_confirmed", True)]
        unlogged_rows = [r for r in rows if not r.get("is_confirmed", True)]
        if confirmed_rows:
            c_last = confirmed_rows[-1]
            lsign = "+" if c_last["profit"] > 0 else ""
            margin_sub = (
                f"최근 감독일보({c_last['date']}) {'잠정 ' if c_last.get('pricing_issues') else ''}{lsign}{c_last['profit']:,}원 ({_margin_text(c_last['margin_pct'])})"
            )
            if unlogged_rows:
                margin_sub += f" · 미작성 최신 {unlogged_rows[-1]['date'][5:]}"
            self._kpi_sub_labels["margin"].configure(text=margin_sub)
        elif unlogged_rows:
            u_last = unlogged_rows[-1]
            self._kpi_sub_labels["margin"].configure(
                text=f"감독미작성 최신({u_last['date']}): 원가 {u_last['total_cost']:,}원"
            )
        else:
            self._kpi_sub_labels["margin"].configure(text="표시할 감독일보 확정 기록 없음")

    def _render_daily_rows(self, rows: list[dict]):
        self.pnl_tree.delete(*self.pnl_tree.get_children())
        self._rows_by_iid.clear()
        self._detail_var.set(
            "행 클릭 시 원가 요약 · 더블클릭 시 자재별 수량과 단가, 일자별 손익 상세 보기"
        )

        for idx, r in enumerate(reversed(rows)):
            if not r.get("is_confirmed", True):
                tag = "unlogged"
            elif r["profit"] < 0:
                tag = "deficit"
            else:
                tag = "even" if idx % 2 == 1 else "odd"
            psign = "+" if r["profit"] > 0 else ""
            w_text = f"{r['worker_count']}명" if r["worker_count"] > 0 else "-"
            margin_text = _margin_text(r["margin_pct"])
            if r.get("pricing_issues") and r["margin_pct"] is not None:
                margin_text = "잠정"
            iid = self.pnl_tree.insert(
                "",
                "end",
                values=(
                    r["date"],
                    "기성 확인 필요" if r.get("pricing_issues") else r["source"],
                    w_text,
                    f"{r['revenue']:,}",
                    f"{r['regular_labor']:,}",
                    f"{r['ot_cost']:,}",
                    f"{r['material_cost']:,}",
                    f"{r['expense_cost']:,}",
                    f"{r['depreciation_cost']:,}",
                    f"{r['indirect_cost']:,}",
                    f"{r['total_cost']:,}",
                    f"{psign}{r['profit']:,}",
                    margin_text,
                ),
                tags=(tag,),
            )
            self._rows_by_iid[iid] = r

    def _on_select_daily_row(self, _event=None):
        sel = self.pnl_tree.selection()
        if not sel:
            return
        r = self._rows_by_iid.get(sel[0])
        if not r:
            return

        exp_parts = []
        if r.get("vehicle_maint_cost"):
            exp_parts.append(f"차량유지({r.get('vehicle_count', 0)}대) {r['vehicle_maint_cost']:,}")
        if r.get("site_consumables_cost"):
            exp_parts.append(f"소모품·복리 {r['site_consumables_cost']:,}")
        if r.get("travel_meal_cost"):
            exp_parts.append(f"출장·식대 {r['travel_meal_cost']:,}")
        if r.get("insurance_cost"):
            exp_parts.append(f"4대보험 {r['insurance_cost']:,}")
        if r.get("outsource_cost"):
            exp_parts.append(f"외주 {r['outsource_cost']:,}")
        exp_desc = " + ".join(exp_parts) if exp_parts else "0"

        rt_note = f" (감독일보 RT {r['rt_film_count']}매)" if r.get("rt_film_count") else ""
        ind_note = (
            f"  |  본사간접비(17%): {r['indirect_cost']:,}원"
            if r.get("indirect_cost")
            else f"  |  (간접비 17% 참고: {r.get('indirect_potential', 0):,}원)"
        )
        status_note = "" if r.get("is_confirmed", True) else " [감독일보 미작성·기성 0원]"
        if r.get("pricing_issues"):
            status_note = " [잠정 손익 · " + " / ".join(r["pricing_issues"]) + "]"
        self._detail_var.set(
            f"[{r['date']}]{status_note} 자재 {r['material_cost']:,}원{rt_note}  |  "
            f"현장·보험경비 {r['expense_cost']:,}원 ({exp_desc})  |  "
            f"감가상각 {r['depreciation_cost']:,}원{ind_note}"
        )

    def _setup_columns(self, tree, key):
        widths = getattr(self.main_app, "tab_config", {}).get(key, {})
        for col in tree["columns"]:
            width = widths.get(col) if isinstance(widths, dict) else None
            if not isinstance(width, int) or width < 50:
                width = tree.column(col, "width")
            tree.column(col, width=width, minwidth=50, stretch=False, anchor="center")
        bar = ttk.Scrollbar(tree.master, orient="horizontal", command=tree.xview)
        tree.configure(xscrollcommand=bar.set)
        bar.pack(side="bottom", fill="x")

        def save_widths(event):
            if self.main_app is None:
                return
            current = {col: tree.column(col, "width") for col in tree["columns"]}
            if current != self.main_app.tab_config.get(key):
                self.main_app.tab_config[key] = current
                self.main_app.save_tab_config()

        tree.bind("<ButtonRelease-1>", save_widths, add="+")

    def _show_daily_costs(self, event):
        if self.pnl_tree.identify_region(event.x, event.y) != "cell":
            return
        r = self._rows_by_iid.get(self.pnl_tree.identify_row(event.y))
        if not r:
            return
        rows = []
        for source, name, qty, divisor, price, amount in r["material_details"]:
            quantity = f"{qty:,g}"
            if source == "감독일보 RT":
                quantity += "매"
                if divisor > 1:
                    quantity += f" ÷ {divisor}매/통"
            rows.append((source, name, quantity, f"{price:,g}", f"{amount:,.2f}".rstrip("0").rstrip(".")))
        for worker, wage in sorted(r["wages"].items()):
            rows.append(("정시 인건비", worker, "1일", f"{wage:,}", f"{wage:,}"))
        for name, count, rate in r["equipment"]:
            rows.append(("감가상각", name, f"{count}대", f"{rate:,.2f}", f"{count * rate:,.2f}"))
        for label, key in (
            ("자재 원가", "material_cost"), ("정시 인건비", "regular_labor"),
            ("OT 수당", "ot_cost"), ("현장·보험경비", "expense_cost"),
            ("감가상각비", "depreciation_cost"), ("본사 간접비", "indirect_cost"),
            ("총원가", "total_cost"), ("예상 기성액", "revenue"), ("당일 순손익", "profit"),
        ):
            rows.append(("손익", label, "", "", f"{r[key]:,}"))
        self._show_detail_table(
            f"{r['date']} 손익 상세",
            ("구분", "항목", "수량 / 배분 기준", "단가(원)", "금액(원)"), rows,
            f"{r['date']}  ·  {self.pnl_tree.item(self.pnl_tree.identify_row(event.y), 'values')[1]}  ·  "
            f"자재 원가 {r['material_cost']:,}원 (합산 후 반올림)",
        )

    def _show_detail_table(self, title, headings, rows, footer):
        win = tk.Toplevel(self)
        win.title(title)
        ttk.Label(win, text=footer, padding=10).pack(anchor="w")
        tree = ttk.Treeview(win, columns=headings, show="headings", height=min(16, len(rows)))
        for col in headings:
            tree.heading(col, text=col)
            tree.column(col, width=135, anchor="center")
        for values in rows:
            tree.insert("", "end", values=values)
        self._setup_columns(tree, "pnl_detail_" + "_".join(headings))
        scroll = ttk.Scrollbar(win, command=tree.yview)
        scroll.pack(side="right", fill="y")
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(fill="both", expand=True)

    def _show_unlogged_costs(self, event=None):
        if not self._unlogged_rows:
            return
        rows = [(r["date"], r["worker_count"], f"{r['direct_cost']:,}", f"{r['indirect_cost']:,}",
                 f"{r['total_cost']:,}") for r in self._unlogged_rows]
        total = sum(r["total_cost"] for r in self._unlogged_rows)
        state = "포함" if self._unlogged_included else "제외"
        self._show_detail_table("감독일보 미작성일 원가", ("작업일", "인원", "직접원가(원)", "본사 간접비(원)", "총원가(원)"),
                                rows, f"미작성 {len(rows)}일 · 원가 {total:,}원 · 손익 계산에서 {state}")

    def _show_overrun(self, event):
        if self.quota_tree.identify_region(event.x, event.y) != "cell":
            return
        iid = self.quota_tree.identify_row(event.y)
        if not iid:
            return
        item = self._quota_by_id[iid]
        if not item["breakdown"]:
            return
        unit = "매" if item["method"] == "RT" else "m"
        rows = [(day, f"{before:,}", f"{qty:,}", f"{excess:,}", f"{rate:,}" if rate else "단가 확인",
                 f"{amount:,}") for day, before, qty, excess, rate, amount in item["breakdown"]]
        self._show_detail_table(
            f"{item['method']} {item['spec']} · 초과분 기성 내역",
            ("작업일", "전일 누적량", "당일 검사량", "당일 초과량", f"단가(원/{unit})", "초과분 기성액(원)"),
            rows, f"계약 예상량 {item['expected']:,}{unit} · 초과 {item['period_excess']:,}{unit} · 합계 {item['overrun_revenue']:,}원",
        )

    def _toggle_quota_filter(self, excess=False):
        if excess:
            self.only_alerts_var.set(False)
        else:
            self.only_excess_var.set(False)
        self._render_quota_rows()

    def _render_quota_rows(self):
        self.quota_tree.delete(*self.quota_tree.get_children())
        alerts = self._cached_quota_alerts
        self._quota_by_id = {}
        monthly = self.month_var.get() not in ("", "전체")
        scope = "당월" if monthly else "누적"
        self.quota_tree.heading("excess", text="당월 신규 초과량" if monthly else "누적 계약 초과량")
        self.quota_tree.heading("amount", text=f"{scope} 초과분 기성액(원)")
        self.excess_filter_text.set(f"{scope} 초과분만 보기")
        non_sub = [a for a in alerts if not a["is_subtotal"]]
        over_cnt = sum(1 for a in non_sub if a["level"] == "overrun")
        warn_cnt = sum(1 for a in non_sub if a["level"] == "warning")
        period = [a for a in non_sub if a["period_excess"] > 0]
        self._quota_summary_var.set(
            f"누적 초과 {over_cnt}건  |  80~100% 소진 {warn_cnt}건  |  단가 확인 {sum(a['missing_rate'] for a in non_sub)}건"
            + (f"  |  당월 신규 초과 {len(period)}건" if monthly else "")
            + f"  |  {scope} 초과분 기성액 {sum(a['overrun_revenue'] for a in period):,}원"
        )
        if self.only_excess_var.get():
            alerts = sorted(period, key=lambda a: a["overrun_revenue"], reverse=True)

        only_alerts = self.only_alerts_var.get()
        for item in alerts:
            if only_alerts and item["level"] == "normal":
                continue
            is_len = item["method"] in ("PAUT", "MT", "PT")
            fmt = (lambda v: f"{v:,.4f}".rstrip("0").rstrip(".")) if is_len else (lambda v: f"{int(round(v)):,}")
            tag = item["level"] if item["level"] in ("overrun", "warning") else (
                "subtotal" if item["is_subtotal"] else "normal"
            )
            if item["missing_rate"] and not item["is_subtotal"]:
                tag = "missing_rate"
            iid = self.quota_tree.insert(
                "",
                "end",
                values=(
                    item["badge"],
                    item["method"],
                    item["spec"],
                    fmt(item["expected"]),
                    fmt(item["cumulative"]),
                    fmt(max(0, item["remaining"])),
                    f"{item['rate_pct']:.1f}%",
                    "—" if item["is_subtotal"] else fmt(item["period_excess"]) + ("m" if is_len else "매"),
                    "—" if item["is_subtotal"] else f"{item['overrun_revenue']:,}" + (" (단가 확인)" if item["missing_rate"] else ""),
                ),
                tags=(tag,),
            )
            self._quota_by_id[iid] = item
