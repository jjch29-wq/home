"""Client, Contract, Flexible Billing & Template Library management tab for NDT-Pro."""
from __future__ import annotations

import csv
import io
import json
import os
from pathlib import Path
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

from tkcalendar import DateEntry

from site_apps.central.src.services.client_contract_store import (
    CONTRACT_TYPE_LABELS,
    delete_client,
    delete_contract,
    load_client_contract_store,
    upsert_client,
    upsert_contract,
    upsert_contracts,
)
from site_apps.central.src.services.flexible_billing_service import (
    calculate_flexible_billing,
    export_flexible_billing_excel,
)
from site_apps.central.src.services.smb_statement_exporter import build_statement_rows
from site_apps.central.src.services.template_library import (
    DEFAULT_CLIENT_KEY,
    SUPPORTED_TEMPLATE_MODES,
    TEMPLATE_CODES,
    list_templates,
    register_catalog_default_templates,
    register_template,
    remove_template,
)
from site_apps.central.src.services.report_catalog_service import (
    has_xls_support,
    import_catalog_clients_to_store,
    load_report_catalog,
    merge_report_catalogs,
    save_report_catalog,
    scan_report_archive,
    scan_single_client_archive,
    search_catalog_items,
)
from site_apps.central.src.site_profile import get_active_profile, get_profiles_root


def _rate_line(fields):
    buffer = io.StringIO()
    csv.writer(buffer).writerow(fields)
    return buffer.getvalue().rstrip("\r\n")


def contract_status_text(scope, total, shown, *, usage_month=""):
    filter_text = f" · 필터: {usage_month} 실적 있음" if usage_month else ""
    return f"{scope} · 전체 {total:,}건 / 표시 {shown:,}건{filter_text}"


class ClientContractTab(ttk.Frame):
    """Unified tab for managing clients, annual/per-job contracts, custom rates, and templates."""

    def __init__(self, parent, main_app=None):
        super().__init__(parent, padding=8)
        self.main_app = main_app
        self.profile = getattr(main_app, "site_profile", None) or get_active_profile()
        self.contract_review_path = Path(get_profiles_root(), self.profile.profile_id, "contract_review.json")
        self._clients_by_id: dict[str, dict] = {}
        self._contracts_by_id: dict[str, dict] = {}

        self._build_ui()
        self.refresh_all()
        if hasattr(self, "design_tree"):
            self.design_tree.selection_set("all")

    def _build_ui(self):
        paned = ttk.PanedWindow(self, orient="horizontal")
        paned.pack(fill="both", expand=True)

        # Left pane: Client master
        left = ttk.LabelFrame(paned, text="🏢 거래처 마스터", padding=8)
        paned.add(left, weight=2)

        left_btns = ttk.Frame(left)
        left_btns.pack(fill="x", pady=(0, 4))
        ttk.Button(left_btns, text="+ 거래처 추가", command=self._add_client, style="Primary.TButton").pack(side="left", padx=2)
        ttk.Button(left_btns, text="✏️ 수정", command=self._edit_selected_client).pack(side="left", padx=2)
        ttk.Button(left_btns, text="🗑️ 삭제", command=self._delete_selected_client, style="Danger.TButton").pack(side="left", padx=2)
        ttk.Button(left_btns, text="🔄 업체목록 반영", command=self._sync_companies_to_app, style="Secondary.TButton").pack(side="right", padx=2)

        catalog_btns = ttk.Frame(left)
        catalog_btns.pack(fill="x", pady=(0, 6))
        ttk.Button(
            catalog_btns,
            text="📂 전체 스캔",
            command=self._scan_report_archive_folder,
            style="Info.TButton",
        ).pack(side="left", padx=2)
        ttk.Button(
            catalog_btns,
            text="🔍 선택 거래처 전수 스캔",
            command=self._scan_selected_client_full,
            style="Warning.TButton",
        ).pack(side="left", padx=2)
        ttk.Button(
            catalog_btns,
            text="📚 카탈로그",
            command=self._open_report_catalog_dialog,
            style="Secondary.TButton",
        ).pack(side="left", padx=2)
        ttk.Button(
            catalog_btns,
            text="📑 전체 계약 보기",
            command=self._show_all_contracts,
            style="Secondary.TButton",
        ).pack(side="right", padx=2)

        c_cols = ("name", "biz_no", "contact", "terms")
        self.client_tree = ttk.Treeview(left, columns=c_cols, show="headings", selectmode="browse")
        self.client_tree.heading("name", text="거래처명")
        self.client_tree.heading("biz_no", text="사업자번호")
        self.client_tree.heading("contact", text="담당자 / 연락처")
        self.client_tree.heading("terms", text="결제조건")
        self.client_tree.column("name", width=150, anchor="w")
        self.client_tree.column("biz_no", width=110, anchor="center")
        self.client_tree.column("contact", width=140, anchor="w")
        self.client_tree.column("terms", width=130, anchor="w")
        self.client_tree.pack(fill="both", expand=True)
        self.client_tree.bind("<<TreeviewSelect>>", self._on_client_select)
        self.client_tree.bind("<Double-1>", lambda _e: self._edit_selected_client())

        design_path = self.contract_review_path.with_name("inspection_design.json")
        if design_path.is_file():
            self._build_inspection_design_list(left, design_path)

        # Right pane: Contracts (top) + Templates (bottom)
        right = ttk.PanedWindow(paned, orient="vertical")
        paned.add(right, weight=3)

        # Contracts section
        ctr_box = ttk.LabelFrame(right, text="📑 계약 및 자유 단가표", padding=8)
        right.add(ctr_box, weight=3)

        self.formal_contract_frame = ttk.Frame(ctr_box)
        self.formal_contract_frame.pack(fill="both", expand=True)
        ctr_btns = ttk.Frame(self.formal_contract_frame)
        ctr_btns.pack(fill="x", pady=(0, 6))
        ttk.Button(ctr_btns, text="+ 계약 추가", command=self._add_contract, style="Primary.TButton").pack(side="left", padx=2)
        if self.profile.site_type == 'smb_general':
            ttk.Button(
                ctr_btns,
                text="📥 업체별 단가 일괄 가져오기",
                command=self._import_work_history_contracts,
                style="Info.TButton",
            ).pack(side="left", padx=2)
        ttk.Button(ctr_btns, text="✏️ 계약·단가표 편집", command=self._edit_selected_contract).pack(side="left", padx=2)
        ttk.Button(ctr_btns, text="🗑️ 삭제", command=self._delete_selected_contract, style="Danger.TButton").pack(side="left", padx=2)
        ttk.Button(ctr_btns, text="📄 기성·청구서 발행", command=self._export_selected_contract_billing, style="Success.TButton").pack(side="right", padx=2)
        self.contract_status_var = tk.StringVar(value="계약 불러오는 중…")
        ttk.Label(ctr_btns, textvariable=self.contract_status_var).pack(side="right", padx=10)

        k_cols = ("contract_name", "contract_type", "period", "budget", "rate_cnt")
        if self.profile.site_type == 'smb_general':
            k_cols += ('actual_usage',)
            actual_bar = ttk.Frame(self.formal_contract_frame)
            actual_bar.pack(fill='x', pady=(0, 6))
            self.actual_month = tk.StringVar(value=datetime.now().strftime('%Y-%m'))
            self.actual_only = tk.BooleanVar(value=False)
            ttk.Label(actual_bar, text='업체 실적 조회월 (YYYY-MM)').pack(side='left', padx=4)
            month_entry = ttk.Entry(actual_bar, textvariable=self.actual_month, width=10)
            month_entry.pack(side='left')
            month_entry.bind('<Return>', lambda _event: self.refresh_actual_usage())
            ttk.Button(actual_bar, text='실적 조회', command=self.refresh_actual_usage).pack(side='left', padx=4)
            ttk.Checkbutton(actual_bar, text='실적 있는 업체만', variable=self.actual_only,
                            command=self.refresh_actual_usage).pack(side='left', padx=4)
            ttk.Button(actual_bar, text='작업내역 보기', command=self._show_actual_usage).pack(side='left', padx=4)
            ttk.Button(actual_bar, text='❔ 단가 연결 안내', command=self._show_rate_workflow_help).pack(side='right', padx=4)
            self.bind('<Map>', self._schedule_actual_usage_refresh, add='+')
        self.contract_tree = ttk.Treeview(self.formal_contract_frame, columns=k_cols, show="headings", selectmode="browse")
        self.contract_tree.heading("contract_name", text="계약명")
        self.contract_tree.heading("contract_type", text="계약유형")
        self.contract_tree.heading("period", text="계약기간")
        self.contract_tree.heading("budget", text="계약총액")
        self.contract_tree.heading("rate_cnt", text="단가항목")
        self.contract_tree.column("contract_name", width=190, anchor="w")
        self.contract_tree.column("contract_type", width=105, anchor="center")
        self.contract_tree.column("period", width=155, anchor="center")
        self.contract_tree.column("budget", width=110, anchor="e")
        self.contract_tree.column("rate_cnt", width=70, anchor="center")
        if 'actual_usage' in k_cols:
            self.contract_tree.heading('actual_usage', text='업체 실적 (건수 · 공급가액)')
            self.contract_tree.column('actual_usage', width=175, anchor='e')
        self.contract_tree.pack(fill="both", expand=True)
        self.contract_tree.bind("<Double-1>", lambda _e: self._edit_selected_contract())
        if hasattr(self, "design_tree"):
            self.review_detail_frame = ttk.Frame(ctr_box)

        # Template library section
        tpl_box = ttk.LabelFrame(right, text="📂 거래처별 성적서·사진대장 템플릿 라이브러리", padding=8)
        right.add(tpl_box, weight=2)

        tpl_btns = ttk.Frame(tpl_box)
        tpl_btns.pack(fill="x", pady=(0, 6))
        self.tpl_mode_var = tk.StringVar(value="RT")
        from site_apps.central.src.services.power_closure_report import enabled as closure_reports_enabled
        ttk.Label(tpl_btns, text="모드:").pack(side="left", padx=(0, 4))
        ttk.Combobox(
            tpl_btns,
            textvariable=self.tpl_mode_var,
            values=tuple(mode for mode in SUPPORTED_TEMPLATE_MODES
                         if mode != "CLOSURE" or closure_reports_enabled(self.profile)),
            state="readonly",
            width=10,
        ).pack(side="left", padx=(0, 6))
        self.tpl_code_var = tk.StringVar(value="미지정")
        ttk.Label(tpl_btns, text="코드").pack(side="left", padx=(0, 4))
        ttk.Combobox(
            tpl_btns, textvariable=self.tpl_code_var, values=("미지정", *TEMPLATE_CODES), state="readonly", width=8,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(tpl_btns, text="+ 템플릿 등록", command=self._register_template, style="Primary.TButton").pack(side="left", padx=2)
        ttk.Button(tpl_btns, text="📥 기본 양식 자동 등록", command=self._import_default_templates_from_catalog, style="Info.TButton").pack(side="left", padx=2)
        ttk.Button(tpl_btns, text="📂 파일 열기", command=self._open_selected_template, style="Secondary.TButton").pack(side="left", padx=2)
        ttk.Button(tpl_btns, text="🗑️ 삭제", command=self._delete_selected_template, style="Danger.TButton").pack(side="left", padx=2)

        t_cols = ("scope", "mode", "code", "filename", "updated_at")
        self.tpl_tree = ttk.Treeview(tpl_box, columns=t_cols, show="headings", selectmode="browse")
        self.tpl_tree.heading("scope", text="적용 대상")
        self.tpl_tree.heading("mode", text="검사 모드")
        self.tpl_tree.heading("code", text="적용 코드")
        self.tpl_tree.heading("filename", text="등록 파일명")
        self.tpl_tree.heading("updated_at", text="갱신일시")
        self.tpl_tree.column("scope", width=130, anchor="center")
        self.tpl_tree.column("mode", width=85, anchor="center")
        self.tpl_tree.column("code", width=75, anchor="center")
        self.tpl_tree.column("filename", width=240, anchor="w")
        self.tpl_tree.column("updated_at", width=140, anchor="center")
        self.tpl_tree.pack(fill="both", expand=True)

    def _selected_client_id(self) -> str | None:
        sel = self.client_tree.selection()
        return sel[0] if sel else None

    def _selected_contract_id(self) -> str | None:
        sel = self.contract_tree.selection()
        return sel[0] if sel else None

    def refresh_all(self):
        store = load_client_contract_store(self.profile)
        self._clients_by_id = {c["client_id"]: c for c in store["clients"]}
        self._contracts_by_id = {ct["contract_id"]: ct for ct in store["contracts"]}

        prev_client = self._selected_client_id()
        self.client_tree.delete(*self.client_tree.get_children())
        for c in store["clients"]:
            contact = f"{c.get('contact_name', '')} {c.get('contact_phone', '')}".strip()
            self.client_tree.insert(
                "",
                "end",
                iid=c["client_id"],
                values=(c.get("name", ""), c.get("biz_no", ""), contact, c.get("payment_terms", "")),
            )
        if prev_client and prev_client in self._clients_by_id:
            self.client_tree.selection_set(prev_client)
        self._refresh_contracts_and_templates()

    def _on_client_select(self, _event=None):
        if self._selected_client_id() and hasattr(self, "design_tree"):
            self._show_formal_contracts()
        self._refresh_contracts_and_templates()

    def _show_all_contracts(self):
        selected_clients = self.client_tree.selection()
        if selected_clients:
            self.client_tree.selection_remove(*selected_clients)
        if hasattr(self, "design_tree"):
            self._show_formal_contracts()
        self._refresh_contracts_and_templates()

    def _refresh_contracts_and_templates(self):
        if hasattr(self, 'actual_month'):
            self.refresh_actual_usage(warn=False)
        else:
            self._render_contracts()

        self._refresh_templates()

    def _render_contracts(self, actual_totals=None, only_with_usage=False):
        client_id = self._selected_client_id()
        selected = self._selected_contract_id()
        self.contract_tree.delete(*self.contract_tree.get_children())
        applicable = [ct for ct in self._contracts_by_id.values()
                      if not client_id or ct.get("client_id") == client_id]
        shown = 0
        for ct in applicable:
            company = str(self._clients_by_id.get(ct.get('client_id'), {}).get('name') or '').strip()
            count, supply = (actual_totals or {}).get(company, (0, 0))
            if only_with_usage and not count:
                continue
            actual = ()
            if hasattr(self, 'actual_month'):
                actual = (f'{count}건 · {supply:,}원' if actual_totals is not None and company else '—',)
            period = f"{ct.get('start_date', '')} ~ {ct.get('end_date', '')}".strip(" ~")
            self.contract_tree.insert(
                "",
                "end",
                iid=ct["contract_id"],
                values=(
                    ct.get("contract_name", ""),
                    CONTRACT_TYPE_LABELS.get(ct.get("contract_type", ""), ct.get("contract_type", "")),
                    period,
                    f"{int(ct.get('budget_amount', 0)):,}원",
                    f"{len(ct.get('rate_items', []))}개",
                ) + actual,
            )
            shown += 1
        if selected and self.contract_tree.exists(selected):
            self.contract_tree.selection_set(selected)
        scope = self._clients_by_id.get(client_id, {}).get("name", "전체 업체") if client_id else "전체 업체"
        usage_month = self.actual_month.get().strip() if only_with_usage else ""
        self.contract_status_var.set(contract_status_text(
            scope, len(applicable), shown, usage_month=usage_month,
        ))

    def _show_rate_workflow_help(self):
        messagebox.showinfo(
            "계약 단가 연결 안내",
            "[거래처·계약 관리]\n"
            "• 업체별 계약 단가와 기본 출장비를 관리합니다.\n\n"
            "[현장별 일일 사용량 기입]\n"
            "• 시공사를 선택하고 [계약 단가…]에서 품목·단가·출장비를 적용합니다.\n\n"
            "[현장 일일기록 / 성적서]\n"
            "• 재질과 관경 후보는 계약 단가가 아니라 기존 성적서 카탈로그에서 조회합니다.\n"
            "• 업체 → 검사방법 → 품명을 먼저 선택해야 재질 후보가 표시됩니다.\n\n"
            "목록이 적게 보이면 [실적 있는 업체만] 필터와 좌측 거래처 선택을 확인하세요.",
            parent=self,
        )

    def _refresh_templates(self):
        client_id = self._selected_client_id()
        self.tpl_tree.delete(*self.tpl_tree.get_children())
        entries = list_templates(profile=self.profile)
        if client_id:
            visible_scopes = {client_id, DEFAULT_CLIENT_KEY}
            entries = [item for item in entries if item.get("client_id", DEFAULT_CLIENT_KEY) in visible_scopes]
        for item in entries:
            cid = item.get("client_id", DEFAULT_CLIENT_KEY)
            scope = "기본 공용" if cid == DEFAULT_CLIENT_KEY else self._clients_by_id.get(cid, {}).get("name", cid)
            code = item.get("code") or ""
            iid = f"{cid}::{item['mode']}::{code}"
            self.tpl_tree.insert(
                "",
                "end",
                iid=iid,
                values=(scope, item.get("mode", ""), code or "미지정", item.get("filename", ""), item.get("updated_at", "")),
            )

    def _open_client_dialog(self, existing: dict | None = None):
        dlg = tk.Toplevel(self)
        dlg.title("거래처 수정" if existing else "거래처 추가")
        dlg.geometry("430x330")
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill="both", expand=True)

        fields = [
            ("name", "거래처명 *"),
            ("biz_no", "사업자번호"),
            ("ceo", "대표자"),
            ("contact_name", "담당자명"),
            ("contact_phone", "연락처"),
            ("contact_email", "이메일"),
            ("payment_terms", "결제조건"),
            ("note", "비고"),
        ]
        vars_map: dict[str, tk.StringVar] = {}
        for row, (key, label) in enumerate(fields):
            ttk.Label(frm, text=label).grid(row=row, column=0, sticky="w", pady=3)
            var = tk.StringVar(value=(existing or {}).get(key, "월말 마감 익월 15일" if key == "payment_terms" else ""))
            vars_map[key] = var
            ttk.Entry(frm, textvariable=var, width=32).grid(row=row, column=1, sticky="ew", pady=3)
        frm.columnconfigure(1, weight=1)

        def save():
            payload = {k: v.get() for k, v in vars_map.items()}
            if existing:
                payload["client_id"] = existing["client_id"]
            try:
                upsert_client(payload, profile=self.profile)
            except Exception as err:
                messagebox.showerror("저장 오류", str(err), parent=dlg)
                return
            dlg.destroy()
            self.refresh_all()
            self._notify_app_companies_changed()

        btns = ttk.Frame(frm)
        btns.grid(row=len(fields), column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(btns, text="취소", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="저장", command=save, style="Primary.TButton").pack(side="right")

    def _notify_app_companies_changed(self):
        if self.main_app and hasattr(self.main_app, "sync_managed_companies_to_tabs"):
            try:
                self.main_app.sync_managed_companies_to_tabs()
            except Exception:
                pass

    def _add_client(self):
        self._open_client_dialog(None)

    def _edit_selected_client(self):
        cid = self._selected_client_id()
        if not cid or cid not in self._clients_by_id:
            messagebox.showinfo("안내", "수정할 거래처를 선택하세요.", parent=self)
            return
        self._open_client_dialog(self._clients_by_id[cid])

    def _delete_selected_client(self):
        cid = self._selected_client_id()
        if not cid or cid not in self._clients_by_id:
            return
        name = self._clients_by_id[cid].get("name", cid)
        if not messagebox.askyesno("삭제 확인", f"거래처 '{name}' 및 소속 계약을 삭제하시겠습니까?", parent=self):
            return
        delete_client(cid, profile=self.profile)
        self.refresh_all()
        self._notify_app_companies_changed()

    def _sync_companies_to_app(self):
        if not self.main_app or not hasattr(self.main_app, "companies"):
            return
        before = len(self.main_app.companies)
        for c in self._clients_by_id.values():
            name = c.get("name", "").strip()
            if name and name not in self.main_app.companies:
                self.main_app.companies.append(name)
        self._notify_app_companies_changed()
        added = max(0, len(self.main_app.companies) - before)
        messagebox.showinfo("동기화 완료", f"거래처 목록을 모든 탭에 반영했습니다. (신규 {added}건)", parent=self)

    def _open_contract_dialog(self, existing: dict | None = None):
        client_id = (existing or {}).get("client_id") or self._selected_client_id()
        if not client_id:
            messagebox.showwarning("거래처 선택", "먼저 좌측에서 거래처를 선택하세요.", parent=self)
            return
        client_name = str(self._clients_by_id.get(client_id, {}).get("name") or "").strip()

        dlg = tk.Toplevel(self)
        dlg.title(f"계약·단가표 편집 — {client_name}" if existing else f"새 계약 추가 — {client_name}")
        dlg.geometry("900x600")
        dlg.minsize(760, 520)
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill="both", expand=True)

        default_type_code = "per_job" if getattr(self.profile, "site_type", "") == "smb_general" else "annual_unit"
        init_type_code = (existing or {}).get("contract_type", default_type_code)
        label_to_code = {label: code for code, label in CONTRACT_TYPE_LABELS.items()}
        type_labels = tuple(CONTRACT_TYPE_LABELS.values())

        name_var = tk.StringVar(value=(existing or {}).get("contract_name") or client_name)
        type_var = tk.StringVar(value=CONTRACT_TYPE_LABELS.get(init_type_code, CONTRACT_TYPE_LABELS[default_type_code]))
        start_var = tk.StringVar(value=(existing or {}).get("start_date", ""))
        end_var = tk.StringVar(value=(existing or {}).get("end_date", ""))
        budget_var = tk.StringVar(value=str((existing or {}).get("budget_amount", 0)))
        trip_var = tk.StringVar(value=str((existing or {}).get("default_trip_fee", 0)))
        lump_var = tk.StringVar(value=str((existing or {}).get("default_lump_sum", 0)))

        top = ttk.Frame(frm)
        top.pack(fill="x")
        ttk.Label(top, text="계약명 *:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(top, textvariable=name_var, width=28).grid(row=0, column=1, sticky="ew", padx=4, pady=3)
        ttk.Label(top, text="계약유형:").grid(row=0, column=2, sticky="w", pady=3)
        ttk.Combobox(top, textvariable=type_var, values=type_labels, state="readonly", width=16).grid(row=0, column=3, sticky="ew", padx=4, pady=3)

        def date_picker(parent, variable):
            initial_text = variable.get().strip()
            picker_kwargs = {}
            if initial_text:
                try:
                    parsed = datetime.strptime(initial_text, "%Y-%m-%d").date()
                    picker_kwargs = {
                        "year": parsed.year,
                        "month": parsed.month,
                        "day": parsed.day,
                    }
                except ValueError:
                    picker_kwargs = {}

            picker = DateEntry(
                parent,
                textvariable=variable,
                width=12,
                date_pattern="yyyy-mm-dd",
                locale="ko_KR",
                state="normal",
                showweeknumbers=True,
                **picker_kwargs,
            )
            picker.configure(validate="none")
            if not initial_text:
                picker._set_text("")
                variable.set("")
            elif not picker_kwargs:
                picker._set_text(initial_text)
                variable.set(initial_text)
            return picker

        ttk.Label(top, text="시작일:").grid(row=1, column=0, sticky="w", pady=3)
        date_picker(top, start_var).grid(row=1, column=1, sticky="ew", padx=4, pady=3)
        ttk.Label(top, text="종료일:").grid(row=1, column=2, sticky="w", pady=3)
        date_picker(top, end_var).grid(row=1, column=3, sticky="ew", padx=4, pady=3)

        ttk.Label(top, text="계약총액:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(top, textvariable=budget_var, width=16).grid(row=2, column=1, sticky="ew", padx=4, pady=3)
        ttk.Label(top, text="기본 출장비 / 일식:").grid(row=2, column=2, sticky="w", pady=3)
        fee_row = ttk.Frame(top)
        fee_row.grid(row=2, column=3, sticky="ew", padx=4, pady=3)
        ttk.Entry(fee_row, textvariable=trip_var, width=9).pack(side="left", padx=(0, 4))
        ttk.Entry(fee_row, textvariable=lump_var, width=9).pack(side="left")
        top.columnconfigure(1, weight=1)
        top.columnconfigure(3, weight=1)

        rate_hdr = ttk.Frame(frm)
        rate_hdr.pack(fill="x", pady=(10, 4))
        ttk.Label(
            rate_hdr,
            text="자유 단가표 (한 줄당: 품목코드, 품목명, 검사방법, 규격, 단위, 단가, 계약수량)",
            font=("Malgun Gothic", 9, "bold"),
        ).pack(side="left")

        rate_frame = ttk.Frame(frm)
        rate_text = tk.Text(rate_frame, height=12, font=("Consolas", 10), wrap="none")
        rate_scroll_y = ttk.Scrollbar(rate_frame, orient="vertical", command=rate_text.yview)
        rate_scroll_x = ttk.Scrollbar(rate_frame, orient="horizontal", command=rate_text.xview)
        rate_text.configure(yscrollcommand=rate_scroll_y.set, xscrollcommand=rate_scroll_x.set)
        if default_type_code == "per_job":
            ttk.Button(
                frm, text="작업내역서 단가 가져오기…",
                command=lambda: self._preview_work_history_rates(dlg, client_name, rate_text, trip_var),
            ).pack(anchor="w", pady=(0, 4))

        def _load_client_catalog_rates():
            catalog = load_report_catalog(self.profile)
            items = search_catalog_items(catalog, client_name=client_name)
            if not items:
                messagebox.showinfo(
                    "카탈로그 품목 없음",
                    f"'{client_name}'의 스캔된 성적서 품목이 없습니다.\n"
                    "먼저 [📂 전체 스캔] 또는 [🔍 선택 거래처 전수 스캔]을 실행해 주세요.",
                    parent=dlg,
                )
                return
            lines = []
            for idx, it in enumerate(items[:40], 1):
                method = it.get("method") or "MT"
                code = f"{method}-{idx:02d}"
                item_nm = str(it.get("item_name") or "").replace(",", " ").strip()
                spec = str(it.get("size") or it.get("standard") or "일반").replace(",", " ").strip()
                lines.append(f"{code}, {item_nm}, {method}, {spec}, EA, 0, 1")
            if rate_text.get("1.0", "end").strip():
                if not messagebox.askyesno("단가표 채우기", f"'{client_name}'의 스캔 품목 {len(lines)}건으로 단가표를 채울까요?", parent=dlg):
                    return
                rate_text.delete("1.0", "end")
            rate_text.insert("1.0", "\n".join(lines))

        ttk.Button(
            rate_hdr,
            text="📚 이 거래처 카탈로그 품목 불러오기",
            command=_load_client_catalog_rates,
            style="Info.TButton",
        ).pack(side="right")

        rate_frame.pack(fill="both", expand=True)
        rate_scroll_y.pack(side="right", fill="y")
        rate_scroll_x.pack(side="bottom", fill="x")
        rate_text.pack(side="left", fill="both", expand=True)
        existing_rates = (existing or {}).get("rate_items") or []
        if existing_rates:
            lines = [
                _rate_line((r.get("code", ""), r.get("name", ""), r.get("method", ""),
                            r.get("spec", ""), r.get("unit", "EA"), r.get("unit_price", 0),
                            r.get("contract_qty", 0)))
                for r in existing_rates
            ]
            rate_text.insert("1.0", "\n".join(lines))

        def save():
            parsed_rates = []
            for raw_line in rate_text.get("1.0", "end").splitlines():
                line = raw_line.strip()
                if not line:
                    continue
                parts = [p.strip() for p in next(csv.reader([line], skipinitialspace=True))]
                while len(parts) < 7:
                    parts.append("")
                parsed_rates.append(
                    {
                        "code": parts[0],
                        "name": parts[1],
                        "method": parts[2],
                        "spec": parts[3],
                        "unit": parts[4] or "EA",
                        "unit_price": parts[5] or 0,
                        "contract_qty": parts[6] or 0,
                    }
                )
            selected_type_label = type_var.get()
            payload = {
                "client_id": client_id,
                "contract_name": name_var.get(),
                "contract_type": label_to_code.get(selected_type_label, selected_type_label),
                "start_date": start_var.get(),
                "end_date": end_var.get(),
                "budget_amount": budget_var.get(),
                "default_trip_fee": trip_var.get(),
                "default_lump_sum": lump_var.get(),
                "rate_items": parsed_rates,
            }
            if existing:
                payload["contract_id"] = existing["contract_id"]
            try:
                upsert_contract(payload, profile=self.profile)
            except Exception as err:
                messagebox.showerror("저장 오류", str(err), parent=dlg)
                return
            dlg.destroy()
            self.refresh_all()
            self._notify_app_companies_changed()

        btns = ttk.Frame(frm)
        btns.pack(fill="x", pady=(10, 0))
        ttk.Button(btns, text="취소", command=dlg.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="계약 저장", command=save, style="Primary.TButton").pack(side="right")

    def _preview_work_history_rates(self, parent, client_name, rate_text, trip_var):
        from site_apps.central.src.services.work_history_rates import (
            read_work_history, recommend_diameter_rates,
        )

        path = filedialog.askopenfilename(parent=parent, filetypes=[("Excel 통합 문서", "*.xlsx")])
        if not path:
            return
        try:
            candidates, trip_history = read_work_history(path, client_name)
        except Exception as err:
            messagebox.showerror("작업내역서 읽기 오류", str(err), parent=parent)
            return
        if not candidates and not trip_history["fees"]:
            messagebox.showinfo("후보 없음", f"'{client_name}'의 단가나 출장비 후보를 찾지 못했습니다.", parent=parent)
            return

        candidates = recommend_diameter_rates(client_name, candidates) + candidates
        preview = tk.Toplevel(parent)
        preview.title(f"작업내역서 단가 후보 - {client_name}")
        preview.geometry("1240x640")
        preview.minsize(920, 480)
        preview.transient(parent)
        preview.protocol("WM_DELETE_WINDOW", preview.destroy)
        frame = ttk.Frame(preview, padding=10)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text=f"{len(candidates):,}개 후보 · Ctrl/Shift로 선택 후 [선택 항목 추가]를 누르고, 계약 저장으로 확정하세요.",
        ).pack(anchor="w")
        if trip_history["fees"]:
            trip_frame = ttk.LabelFrame(frame, text="출장비 후보", padding=6)
            trip_frame.pack(fill="x", pady=(6, 0))
            fee_choices = {f"{fee:,}원 ({count:,}행)": fee for fee, count in trip_history["fees"]}
            fee_picker = ttk.Combobox(trip_frame, values=tuple(fee_choices), state="readonly", width=24)
            fee_picker.pack(side="left")

            def apply_trip_fee():
                fee = fee_choices.get(fee_picker.get())
                if fee is None:
                    messagebox.showinfo("출장비 선택", "적용할 출장비 후보를 선택하세요.", parent=preview)
                    return
                if messagebox.askyesno(
                    "기본 출장비 적용",
                    f"기본 출장비를 {fee:,}원으로 입력할까요? 계약 저장을 눌러 확정하세요.",
                    parent=preview,
                ):
                    trip_var.set(str(fee))
                    preview.destroy()

            ttk.Button(trip_frame, text="기본 출장비에 입력", command=apply_trip_fee).pack(side="left", padx=6)
            ttk.Label(
                trip_frame,
                text=f'공백 {trip_history["blank_rows"]:,}행 · 같은 날 출장비가 여러 행에 기록된 날짜 '
                     f'{trip_history["multiple_rows_days"]:,}일 · 방문별 부과 기준 확인',
            ).pack(side="left")

        action_bar = ttk.Frame(frame)
        action_bar.pack(side="bottom", fill="x")
        detail_text = tk.Text(frame, height=4, wrap="word", state="disabled")
        detail_text.pack(side="bottom", fill="x", pady=(0, 8))

        list_frame = ttk.Frame(frame)
        list_frame.pack(fill="both", expand=True, pady=8)
        columns = ("job", "item", "detail", "method", "spec", "unit", "price", "count", "latest")
        tree = ttk.Treeview(list_frame, columns=columns, show="headings", selectmode="extended")
        for key, title, width in zip(
            columns, ("공사명", "품명", "검사내역", "검사방법", "필름규격", "단위", "단가", "건수", "최근 작업일"),
            (210, 145, 250, 80, 120, 60, 100, 60, 100),
        ):
            tree.heading(key, text=title)
            tree.column(key, width=width, stretch=key == "job")
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)
        for index, item in enumerate(candidates):
            tree.insert("", "end", iid=str(index), values=(
                "추천 규칙" if item.get("recommended") else item["job"],
                item["item"], item["spec"] if item.get("recommended") else " / ".join(item["detail"].splitlines()),
                item["method"], item["spec"], item["unit"],
                f'{item["price"]:,}', item["count"], item["latest"],
            ))

        def show_detail(_event=None):
            selected = tree.selection()
            item = candidates[int(tree.focus() or selected[0])] if selected else None
            detail_text.configure(state="normal")
            detail_text.delete("1.0", "end")
            if item:
                detail_text.insert("1.0", f'품명  {item["item"] or "기록 없음"}\n검사내역\n{item["detail"] or "기록 없음"}')
            detail_text.configure(state="disabled")

        tree.bind("<<TreeviewSelect>>", show_detail)

        def apply_selected():
            if not tree.selection():
                messagebox.showinfo("단가 선택", "추가할 단가를 선택하세요.", parent=preview)
                return
            current = rate_text.get("1.0", "end-1c")
            codes = {line.split(",", 1)[0].strip() for line in current.splitlines()}
            lines = []
            for index in tree.selection():
                item = candidates[int(index)]
                if item["code"] in codes:
                    continue
                fields = (item["code"], item["item"] or item["job"] or item["method"], item["method"],
                          item["spec"], item["unit"], str(item["price"]), "0")
                lines.append(_rate_line(fields))
            if not lines:
                messagebox.showinfo("이미 추가된 단가", "선택한 후보가 이미 편집 중인 단가표에 있습니다.", parent=preview)
                return
            rate_text.insert("end-1c", ("\n" if current and not current.endswith("\n") else "") + "\n".join(lines))
            preview.destroy()

        ttk.Button(action_bar, text="선택 항목 추가", command=apply_selected, style="Primary.TButton").pack(side="right")
        ttk.Button(action_bar, text="취소", command=preview.destroy).pack(side="right", padx=6)
        preview.wait_visibility()
        preview.grab_set()
        parent.wait_window(preview)
        parent.grab_set()

    def _import_work_history_contracts(self):
        from site_apps.central.src.services.work_history_rates import (
            read_work_history_for_clients,
            recommend_diameter_rates,
        )

        path = filedialog.askopenfilename(parent=self, filetypes=[("Excel 통합 문서", "*.xlsx")])
        if not path:
            return
        try:
            grouped = read_work_history_for_clients(path, self._clients_by_id.values())
        except Exception as err:
            messagebox.showerror(
                "업체별 단가 읽기 오류",
                f"프로필: {self.profile.display_name}\n파일: {path}\n\n{err}",
                parent=self,
            )
            return
        if not grouped:
            messagebox.showinfo("단가 후보 없음", "등록 거래처와 일치하는 단가 내역을 찾지 못했습니다.", parent=self)
            return

        clients_with_contract = {ct.get("client_id") for ct in self._contracts_by_id.values()}
        preview = tk.Toplevel(self)
        preview.title("업체별 작업내역 단가 일괄 가져오기")
        preview.geometry("920x650")
        preview.minsize(760, 480)
        preview.transient(self.winfo_toplevel())
        frame = ttk.Frame(preview, padding=10)
        frame.pack(fill="both", expand=True)
        eligible = [cid for cid in grouped if cid not in clients_with_contract and grouped[cid]["candidates"]]
        ttk.Label(
            frame,
            text=(f"등록 거래처 매칭 {len(grouped):,}개 · 신규 등록 가능 {len(eligible):,}개 · "
                  "기존 계약 업체는 보호를 위해 건너뜁니다."),
        ).pack(anchor="w", pady=(0, 6))
        ttk.Label(frame, text=f"원본: {path}", foreground="#555555").pack(anchor="w", pady=(0, 6))

        columns = ("client", "rates", "rows", "trip", "status")
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="extended")
        for key, title, width in (
            ("client", "거래처", 220), ("rates", "단가항목", 90), ("rows", "근거 건수", 90),
            ("trip", "추천 출장비", 120), ("status", "등록 상태", 230),
        ):
            tree.heading(key, text=title)
            tree.column(key, width=width, anchor="w" if key in ("client", "status") else "center")
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)
        for client_id, info in sorted(grouped.items(), key=lambda item: item[1]["client_name"]):
            candidates = info["candidates"]
            rows = sum(item["count"] for item in candidates)
            fees = info["trip"]["fees"]
            trip_fee = fees[0][0] if fees else 0
            has_contract = client_id in clients_with_contract
            status = "기존 계약 있음 — 건너뜀" if has_contract else ("등록 가능" if candidates else "단가 없음")
            tree.insert("", "end", iid=client_id, values=(
                info["client_name"], len(candidates), rows,
                f"{trip_fee:,}원" if trip_fee else "—", status,
            ))
        if eligible:
            tree.selection_set(*eligible)

        actions = ttk.Frame(frame)
        actions.pack(fill="x", pady=(8, 0))

        def save_selected():
            selected = [cid for cid in tree.selection() if cid in eligible]
            if not selected:
                messagebox.showinfo("업체 선택", "신규 등록할 업체를 선택하세요.", parent=preview)
                return
            if not messagebox.askyesno(
                "업체별 단가 등록",
                f"선택한 {len(selected):,}개 업체의 추천 단가 계약을 등록할까요?\n기존 계약은 변경하지 않습니다.",
                parent=preview,
            ):
                return
            payloads = []
            try:
                for client_id in selected:
                    info = grouped[client_id]
                    candidates = recommend_diameter_rates(info["client_name"], info["candidates"]) + info["candidates"]
                    fees = info["trip"]["fees"]
                    rate_items = [
                        {
                            "code": item["code"],
                            "name": item["item"] or item["job"] or item["method"],
                            "method": item["method"],
                            "spec": item["spec"],
                            "unit": item["unit"],
                            "unit_price": item["price"],
                            "contract_qty": 0,
                        }
                        for item in candidates
                    ]
                    payloads.append({
                        "client_id": client_id,
                        "contract_name": f'{info["client_name"]} - 작업내역 추천 단가',
                        "contract_type": "per_job",
                        "default_trip_fee": fees[0][0] if fees else 0,
                        "rate_items": rate_items,
                        "note": f"작업내역서 일괄 가져오기: {Path(path).name}",
                    })
                added = len(upsert_contracts(payloads, profile=self.profile))
            except Exception as err:
                self.refresh_all()
                messagebox.showerror(
                    "업체별 단가 등록 오류",
                    f"등록하지 못했습니다. 기존 계약 데이터는 유지됩니다.\n{err}",
                    parent=preview,
                )
                return
            preview.destroy()
            self.actual_only.set(False)
            self.refresh_all()
            messagebox.showinfo(
                "등록 완료",
                f"{added:,}개 업체의 추천 단가 계약을 등록했습니다.\n전체 계약이 보이도록 실적 필터를 해제했습니다.",
                parent=self,
            )

        ttk.Button(actions, text="선택 업체 등록", command=save_selected, style="Primary.TButton").pack(side="right")
        ttk.Button(actions, text="취소", command=preview.destroy).pack(side="right", padx=6)
        preview.wait_visibility()
        preview.grab_set()
        self.wait_window(preview)

    def _add_contract(self):
        self._open_contract_dialog(None)

    def _edit_selected_contract(self):
        ct_id = self._selected_contract_id()
        if not ct_id or ct_id not in self._contracts_by_id:
            messagebox.showinfo("안내", "편집할 계약을 선택하세요.", parent=self)
            return
        self._open_contract_dialog(self._contracts_by_id[ct_id])

    def _delete_selected_contract(self):
        ct_id = self._selected_contract_id()
        if not ct_id or ct_id not in self._contracts_by_id:
            return
        name = self._contracts_by_id[ct_id].get("contract_name", ct_id)
        if not messagebox.askyesno("삭제 확인", f"계약 '{name}'을(를) 삭제하시겠습니까?", parent=self):
            return
        delete_contract(ct_id, profile=self.profile)
        self.refresh_all()

    def _build_inspection_design_list(self, parent, design_path):
        frame = ttk.LabelFrame(parent, text="설계 내역", padding=6)
        frame.pack(fill="x", pady=(8, 0))
        try:
            self.inspection_design = json.loads(design_path.read_text(encoding="utf-8"))
        except (OSError, ValueError) as error:
            ttk.Label(frame, text=f"설계 내역을 열 수 없습니다. {error}", wraplength=480).pack(anchor="w")
            return
        self.design_tree = ttk.Treeview(frame, columns=("scope", "detail"), show="headings",
                                        selectmode="browse", height=5)
        self.design_tree.heading("scope", text="구분")
        self.design_tree.heading("detail", text="조회 내용")
        self.design_tree.column("scope", width=145, stretch=False)
        self.design_tree.column("detail", width=240)
        self.design_tree.insert("", "end", iid="all", values=("전체 · 검사법별", "1~4CC 배정량 및 설계금액"))
        for section, data in self.inspection_design["sections"].items():
            self.design_tree.insert("", "end", iid=section, values=(section, f"설계 검사항목 {len(data['items'])}개"))
        self.design_tree.pack(fill="x")
        self.design_tree.bind("<<TreeviewSelect>>", self._show_inspection_design)
        ttk.Button(frame, text="등록 계약 목록", command=self._show_formal_contracts).pack(anchor="e", pady=(4, 0))

    def _show_inspection_design(self, _event=None):
        selection = self.design_tree.selection()
        if not selection:
            return
        selected_client = self.client_tree.selection()
        if selected_client:
            self.client_tree.selection_remove(*selected_client)
        selected_contract = self.contract_tree.selection()
        if selected_contract:
            self.contract_tree.selection_remove(*selected_contract)
        self.formal_contract_frame.pack_forget()
        self.review_detail_frame.pack(fill="both", expand=True)
        self._render_inspection_design(selection[0])

    def _show_formal_contracts(self):
        selection = self.design_tree.selection()
        if selection:
            self.design_tree.selection_remove(*selection)
        self.review_detail_frame.pack_forget()
        self.formal_contract_frame.pack(fill="both", expand=True)

    @staticmethod
    def _design_table(parent, columns, height):
        table = ttk.Treeview(parent, columns=[key for key, _, _ in columns],
                             show="headings", height=height, selectmode="browse")
        for key, label, width in columns:
            table.heading(key, text=label)
            table.column(key, width=width, minwidth=40, anchor="w" if key == "name" else "center")
        return table

    def _render_inspection_design(self, scope, compare=False):
        frame = self.review_detail_frame
        for child in frame.winfo_children():
            child.destroy()
        design = self.inspection_design
        sections = design["sections"]
        header = ttk.Frame(frame)
        header.pack(fill="x", pady=(0, 6))
        title = "1~4CC 전체 · 검사법별 설계 내역" if scope == "all" else f"{scope} 설계 내역"
        ttk.Label(header, text=title).pack(side="left")
        if scope == "2CC" and self.contract_review_path.is_file():
            ttk.Button(header, text="설계 보기" if compare else "준공 대조",
                       command=lambda: self._render_inspection_design(scope, not compare)).pack(side="right")
        if compare:
            try:
                draft = json.loads(self.contract_review_path.read_text(encoding="utf-8"))
            except (OSError, ValueError) as error:
                ttk.Label(frame, text=f"준공 대조 내역을 열 수 없습니다. {error}").pack(anchor="w")
                return
            self._build_contract_review_detail(frame, draft)
            return

        def quantity(value):
            return f"{value:,.6f}".rstrip("0").rstrip(".")

        columns = [("method", "검사법", 108), ("unit", "단위", 55), ("qty", "설계량", 100)]
        if scope == "all":
            columns.extend((cc, cc, 90) for cc in sections)
        columns.extend((("rate", "설계단가(원)", 115), ("fee", "설계 검사비(원)", 125)))
        table = self._design_table(frame, columns, 4)
        table.pack(fill="x")
        quantities = design["totals"] if scope == "all" else sections[scope]["qty"]
        fees = design["design_fees"] if scope == "all" else {
            method: qty * design["rates"][method] for method, qty in quantities.items()
        }
        for method, qty in quantities.items():
            values = ["UT(PAUT 포함)" if method == "UT" else method,
                      "본" if method == "ECT" else "m", quantity(qty)]
            if scope == "all":
                values.extend(quantity(data["qty"][method]) for data in sections.values())
            values.extend((f"{design['rates'][method]:,.3f}", f"{fees[method]:,.0f}"))
            table.insert("", "end", iid=method, values=values)

        insurance = design["insurance"] if scope == "all" else sections[scope]["insurance"]
        supply = sum(fees.values()) + insurance
        totals = f"검사비 {sum(fees.values()):,.0f}원  ·  공제료 {insurance:,.0f}원  ·  공급가액 {supply:,.0f}원"
        if scope == "all":
            totals += f"  ·  부가세 {design['vat']:,}원  ·  합계 {supply + design['vat']:,.0f}원"
        ttk.Label(frame, text=totals, wraplength=900).pack(anchor="w", pady=(6, 4))
        ttk.Label(frame, text=design["source"], wraplength=850).pack(anchor="w")
        if scope == "all":
            return

        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=(6, 2))
        label = ttk.Label(bar, text="전체 검사항목")
        label.pack(side="left")
        ttk.Button(bar, text="전체 보기", command=lambda: table.selection_remove(*table.selection())).pack(side="right")
        area = ttk.Frame(frame)
        area.pack(fill="both", expand=True)
        items = self._design_table(area, (
            ("code", "항목코드", 85), ("part", "설비 파트", 100), ("name", "검사부위", 360),
            ("method", "검사방법", 75), ("qty", "설계량", 90), ("unit", "단위", 55),
        ), 8)
        scroll = ttk.Scrollbar(area, orient="vertical", command=items.yview)
        items.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        items.pack(side="left", fill="both", expand=True)

        def filter_items(_event=None):
            selected = table.selection()
            method = selected[0] if selected else None
            label.configure(text=f"{method} 검사항목" if method else "전체 검사항목")
            items.delete(*items.get_children())
            for item in sections[scope]["items"]:
                if not method or item["group"] == method:
                    items.insert("", "end", values=(item["code"], item["part"], item["name"],
                        item["method"], quantity(item["qty"]), "본" if item["group"] == "ECT" else "m"))

        table.bind("<<TreeviewSelect>>", filter_items)
        filter_items()

    def _build_contract_review_detail(self, frame, draft):
        ttk.Label(frame, text=f"{draft['contract_no']} · {draft['contract_name']}").pack(anchor="w")
        ttk.Label(frame, text=f"검토 구간 {draft['reviewed_scope']}   계약자 {draft['contractor']}").pack(anchor="w")
        ttk.Label(frame, text="설계서·준공서류 기준으로 대조한 수량입니다.").pack(anchor="w", pady=(3, 8))
        columns = (
            ("name", "검사 품목", 240), ("unit", "단위", 50),
            ("design_qty", "설계서 설계량", 105), ("report_design_qty", "보고서 설계량", 96),
            ("detail_qty", "조서 기성물량", 96), ("report_qty", "보고서 시공량", 96),
            ("report_rate", "보고서 단가(원)", 104), ("status", "대조 상태", 85),
        )
        table = ttk.Treeview(frame, columns=[key for key, _, _ in columns], show="headings", height=4)
        for key, label, width in columns:
            table.heading(key, text=label)
            table.column(key, width=width, anchor="w" if key == "name" else "e")
        for item in draft["rate_items"]:
            design_qty = self.inspection_design["sections"]["2CC"]["qty"][item["method"]]
            values = dict(item, design_qty=f"{design_qty:,.4f}".rstrip("0").rstrip("."),
                          status="실적 확인 필요" if item["detail_qty"] != item["report_qty"] else "실적 일치")
            table.insert("", "end", values=[
                f"{values[key]:,}" if key == "report_rate" else values[key] for key, _, _ in columns
            ])
        table.pack(fill="x")
        ttk.Label(frame, text="확인할 계약·정산 근거").pack(anchor="w", pady=(12, 4))
        for check in draft["checks"]:
            ttk.Label(frame, text=f"• {check}", wraplength=680).pack(anchor="w")
        ttk.Label(frame, text="\n".join(draft["sources"]), wraplength=680).pack(anchor="w", pady=8)

    def _export_selected_contract_billing(self):
        ct_id = self._selected_contract_id()
        if not ct_id or ct_id not in self._contracts_by_id:
            messagebox.showinfo("안내", "청구서를 발행할 계약을 선택하세요.", parent=self)
            return
        contract = self._contracts_by_id[ct_id]
        client = self._clients_by_id.get(contract.get("client_id", ""))
        if self.profile.site_type == "annual_contract" and self.contract_review_path.with_name("inspection_design.json").is_file():
            messagebox.showinfo("기성·청구서 발행", "기성 정산(NDT)에서 계약과 회차를 선택해 청구서를 출력하세요.", parent=self)
            return
        if self.profile.site_type == 'smb_general':
            self._export_smb_actual_billing(contract, client)
            return
        fp = filedialog.asksaveasfilename(
            title="유연 기성·청구서 저장",
            defaultextension=".xlsx",
            initialfile=f"{contract.get('contract_name', '기성청구서')}.xlsx",
            filetypes=[("Excel 파일", "*.xlsx")],
            parent=self,
        )
        if not fp:
            return
        usage = [
            {"code": item["code"], "qty": item.get("contract_qty", 0)}
            for item in contract.get("rate_items", [])
        ]
        if contract.get("default_trip_fee", 0) or contract.get("default_lump_sum", 0):
            usage.append(
                {
                    "name": "기본 출장비/일식",
                    "qty": 0,
                    "trip_fee": contract.get("default_trip_fee", 0),
                    "lump_sum": contract.get("default_lump_sum", 0),
                }
            )
        result = calculate_flexible_billing(contract, usage)
        export_flexible_billing_excel(contract, client, result, fp)
        messagebox.showinfo(
            "발행 완료",
            f"공급가액: {result['supply_total']:,}원\n"
            f"부가세(10%): {result['vat_total']:,}원\n"
            f"총 청구금액: {result['grand_total']:,}원",
            parent=self,
        )

    def _actual_usage_month(self, warn=True):
        period = self.actual_month.get().strip()
        try:
            month = datetime.strptime(period, '%Y-%m')
            if month.strftime('%Y-%m') == period:
                return month
        except ValueError:
            pass
        if warn:
            messagebox.showwarning('조회월 확인', '조회월을 YYYY-MM 형식으로 입력해주세요.', parent=self)
        return None

    def _schedule_actual_usage_refresh(self, event=None):
        if event is not None and event.widget is not self:
            return
        pending = getattr(self, '_actual_usage_after_id', None)
        if pending is not None:
            try:
                self.after_cancel(pending)
            except tk.TclError:
                pass
        self._actual_usage_after_id = self.after_idle(self._refresh_actual_usage_if_mapped)

    def _refresh_actual_usage_if_mapped(self):
        self._actual_usage_after_id = None
        if self.winfo_ismapped():
            self.refresh_actual_usage(warn=False)

    def refresh_actual_usage(self, warn=True):
        month = self._actual_usage_month(warn)
        totals = {}
        records = getattr(self.main_app, 'daily_usage_df', None)
        contract_version = tuple(sorted(
            (contract_id, str(contract.get('updated_at') or ''))
            for contract_id, contract in self._contracts_by_id.items()
        ))
        cache_key = (
            month.strftime('%Y-%m') if month else '', bool(self.actual_only.get()),
            id(records), len(records) if records is not None else -1,
            getattr(self.main_app, '_last_loaded_db_mtime', None), contract_version,
        )
        if not warn and cache_key == getattr(self, '_actual_usage_cache_key', None):
            return
        if month and records is not None and {'Date', '업체명'} <= set(records.columns):
            companies = {str(client.get('name') or '').strip() for client in self._clients_by_id.values()} - {''}
            actual = records[records['업체명'].astype(str).str.strip().isin(companies)]
            for row in build_statement_rows(actual, year=month.year, month=month.month)['rows']:
                count, supply = totals.get(row['company'], (0, 0))
                totals[row['company']] = count + 1, supply + row['supply']
        self._render_contracts(totals if month else None, only_with_usage=bool(month and self.actual_only.get()))
        self._actual_usage_cache_key = cache_key

    def _show_actual_usage(self):
        contract = self._contracts_by_id.get(self._selected_contract_id(), {})
        client = self._clients_by_id.get(contract.get('client_id'), {})
        company = str(client.get('name') or '').strip()
        if not company:
            messagebox.showinfo('작업내역 보기', '작업내역을 볼 업체의 계약 행을 선택하세요.', parent=self)
            return
        month = self._actual_usage_month()
        if not month:
            return
        self.refresh_actual_usage(warn=False)
        records = getattr(self.main_app, 'daily_usage_df', None)
        if records is None or not {'Date', '업체명'} <= set(records.columns):
            records = None
        summary = build_statement_rows(records, year=month.year, month=month.month, company=company)
        if not summary['rows']:
            messagebox.showinfo('작업내역 없음', f'{month:%Y-%m} {company}에 저장된 작업내역이 없습니다.', parent=self)
            return

        dialog = tk.Toplevel(self)
        dialog.title(f'{company} 작업내역 · {month:%Y-%m}')
        dialog.transient(self.winfo_toplevel())
        ttk.Label(dialog, text=f"{len(summary['rows'])}건 · 공급가액 {summary['supply_total']:,}원", padding=8).pack(anchor='w')
        frame = ttk.Frame(dialog, padding=(8, 0, 8, 8))
        frame.pack(fill='both', expand=True)
        columns = ('date', 'site', 'method', 'item', 'qty', 'inspection_fee', 'trip_fee')
        labels = ('작업일', '현장', '검사방법', '검사품명', '수량', '검사비', '출장비')
        widths = (100, 145, 80, 150, 65, 95, 95)
        if any(row['lump_sum'] for row in summary['rows']):
            columns += ('lump_sum',)
            labels += ('일식',)
            widths += (95,)
        columns += ('supply',)
        labels += ('공급가액',)
        widths += (105,)
        tree = ttk.Treeview(frame, columns=columns, show='headings', height=12)
        scroll = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        tree.pack(side='left', fill='both', expand=True)
        for key, label, width in zip(columns, labels, widths):
            tree.heading(key, text=label)
            tree.column(key, width=width, anchor='e' if key in columns[4:] else 'w')
        for row in summary['rows']:
            tree.insert('', 'end', values=(*(row[key] for key in columns[:4]), f"{row['qty']:g}",
                                          *(f'{row[key]:,}원' for key in columns[5:])))

    def _export_smb_actual_billing(self, contract, client):
        from site_apps.central.src.services.smb_statement_exporter import export_smb_statement_excel

        company = str((client or {}).get('name') or '').strip()
        records = getattr(self.main_app, 'daily_usage_df', None)
        if not company or records is None or not {'Date', '업체명'} <= set(records.columns):
            messagebox.showwarning('청구 실적 확인', '거래처와 저장된 일일기록의 업체명·날짜를 확인해주세요.', parent=self)
            return
        period = simpledialog.askstring('청구월 선택', f'{company}의 청구월을 입력하세요 (YYYY-MM).',
                                        initialvalue=self.actual_month.get().strip(), parent=self)
        if period is None:
            return
        period = period.strip()
        try:
            month = datetime.strptime(period, '%Y-%m')
            if month.strftime('%Y-%m') != period:
                raise ValueError(period)
        except ValueError:
            messagebox.showwarning('청구월 확인', '청구월을 YYYY-MM 형식으로 입력해주세요.', parent=self)
            return

        filters = dict(year=month.year, month=month.month, company=company)
        records = records.copy(deep=True)
        summary = build_statement_rows(records, **filters)
        if not summary['rows']:
            messagebox.showinfo('청구 실적 없음', f'{period}에 저장된 {company} 작업실적이 없습니다.', parent=self)
            return
        contract_name = str(contract.get('contract_name') or company)
        totals = (f"공급가액 {summary['supply_total']:,}원\n부가세 {summary['vat_total']:,}원\n"
                  f"총 청구금액 {summary['grand_total']:,}원")
        if not messagebox.askyesno('기성·청구서 발행 확인',
                                   f"{contract_name}\n{period} {company} 작업실적 {len(summary['rows'])}건\n\n{totals}",
                                   parent=self):
            return
        filename = filedialog.asksaveasfilename(title='기성·청구서 저장', defaultextension='.xlsx',
                                                initialfile=f'기성청구서_{company}_{period}.xlsx',
                                                filetypes=[('Excel 파일', '*.xlsx')], parent=self)
        if not filename:
            return
        try:
            export_smb_statement_excel(records, filename, contract_name=contract_name, **filters)
        except Exception as error:
            messagebox.showerror('발행 오류', str(error), parent=self)
            return
        messagebox.showinfo('발행 완료', f'{totals}\n\n{filename}', parent=self)

    def _register_template(self):
        fp = filedialog.askopenfilename(
            title="성적서/사진대장 템플릿 선택",
            filetypes=[("Excel 파일", "*.xlsx *.xlsm *.xls"), ("모든 파일", "*.*")],
            parent=self,
        )
        if not fp:
            return
        client_id = self._selected_client_id() or DEFAULT_CLIENT_KEY
        mode = self.tpl_mode_var.get()
        code = self.tpl_code_var.get()
        try:
            entry = register_template(fp, mode, client_id=client_id, code=code if code != "미지정" else "", profile=self.profile)
        except Exception as err:
            messagebox.showerror("등록 오류", str(err), parent=self)
            return
        self._refresh_contracts_and_templates()
        if entry.get("converted_from_xls"):
            messagebox.showinfo(
                "템플릿 변환·등록 완료",
                f"구형 .xls 파일을 .xlsx로 자동 변환해 등록했습니다:\n{entry.get('filename', '')}",
                parent=self,
            )

    def _import_default_templates_from_catalog(self):
        catalog = load_report_catalog(self.profile)
        if not catalog.get("templates"):
            default_tpl_dir = r"N:\개인\1.5 2025 성적서\＊성적서 양식"
            if os.path.isdir(default_tpl_dir):
                found = []
                for fname in sorted(os.listdir(default_tpl_dir)):
                    fpath = os.path.join(default_tpl_dir, fname)
                    if os.path.isfile(fpath) and os.path.splitext(fname)[1].lower() in (".xlsx", ".xlsm", ".xls"):
                        mode = "MT" if "MT" in fname.upper() else ("PT" if "PT" in fname.upper() else ("RT" if "RT" in fname.upper() else ""))
                        if mode:
                            found.append({"name": fname, "mode": mode, "path": fpath})
                catalog = {"templates": found}
        if not catalog.get("templates"):
            messagebox.showinfo(
                "기본 양식 없음",
                "스캔된 기본 양식(＊성적서 양식)이 없습니다.\n먼저 [📂 전체 스캔]을 실행하거나 [+ 템플릿 등록]으로 직접 등록해 주세요.",
                parent=self,
            )
            return
        try:
            registered = register_catalog_default_templates(catalog, profile=self.profile)
        except Exception as err:
            messagebox.showerror("등록 오류", str(err), parent=self)
            return
        self._refresh_contracts_and_templates()
        names = ", ".join(f"{e['mode']}({e['filename']})" for e in registered)
        messagebox.showinfo("기본 양식 등록 완료", f"공통 기본 양식 {len(registered)}건을 등록했습니다:\n{names}", parent=self)

    def _open_selected_template(self):
        sel = self.tpl_tree.selection()
        if not sel:
            return
        cid, mode, code = sel[0].split("::", 2)
        entries = list_templates(client_id=cid, profile=self.profile)
        target = next((e for e in entries if e.get("mode") == mode and (e.get("code") or "") == code), None)
        if target and os.path.isfile(target.get("path", "")):
            try:
                os.startfile(target["path"])
            except Exception as err:
                messagebox.showerror("열기 오류", str(err), parent=self)

    def _delete_selected_template(self):
        sel = self.tpl_tree.selection()
        if not sel:
            return
        cid, mode, code = sel[0].split("::", 2)
        remove_template(mode, client_id=cid, code=code, profile=self.profile)
        self._refresh_contracts_and_templates()

    def _scan_report_archive_folder(self):
        """Read-only background scan of an existing per-client NDT report archive folder."""
        import threading

        existing = load_report_catalog(self.profile)
        initial_dir = (existing.get("source_roots") or [""])[0]
        if not initial_dir or not os.path.isdir(initial_dir):
            default_mybox = r"N:\개인\1.5 2025 성적서"
            initial_dir = default_mybox if os.path.isdir(default_mybox) else ""
        folder = filedialog.askdirectory(
            title="기존 성적서 폴더 선택 (읽기 전용 스캔)",
            initialdir=initial_dir or None,
            parent=self,
        )
        if not folder:
            return

        merge_with_existing = True
        if existing.get("clients") or existing.get("items"):
            choice = messagebox.askyesnocancel(
                "카탈로그 저장 방식 선택",
                f"이미 저장된 성적서 카탈로그가 있습니다.\n"
                f"(기존 폴더 {len(existing.get('source_roots') or [])}개 · 품목 {len(existing.get('items') or [])}건)\n\n"
                "- [예]: 기존 데이터에 이번 폴더를 누적 병합 (2024+2025+2026 권장)\n"
                "- [아니오]: 기존 카탈로그를 비우고 이번 폴더만 새로 저장",
                parent=self,
            )
            if choice is None:
                return
            merge_with_existing = bool(choice)

        cancel_event = threading.Event()
        prog_win = tk.Toplevel(self)
        prog_win.title("📂 성적서 폴더 스캔 중...")
        prog_win.geometry("460x145")
        prog_win.resizable(False, False)
        prog_win.transient(self.winfo_toplevel())

        ttk.Label(prog_win, text=f"폴더: {folder}", wraplength=430).pack(anchor="w", padx=14, pady=(12, 4))
        status_var = tk.StringVar(value="준비 중...")
        ttk.Label(prog_win, textvariable=status_var, foreground="#1d4ed8").pack(anchor="w", padx=14, pady=(0, 6))
        pbar = ttk.Progressbar(prog_win, mode="indeterminate")
        pbar.pack(fill="x", padx=14, pady=(0, 10))
        pbar.start(12)

        def _on_cancel():
            cancel_event.set()
            status_var.set("취소 요청됨... 현재 파일 마무리 중")

        ttk.Button(prog_win, text="취소", command=_on_cancel).pack(pady=(0, 8))
        prog_win.protocol("WM_DELETE_WINDOW", _on_cancel)

        state: dict = {"label": "준비 중...", "count": 0, "done": False, "catalog": None, "error": None}

        def _progress(name: str):
            if "(" not in name:
                state["count"] += 1
            state["label"] = f"[{state['count']}번째 거래처] {name}"

        def _worker():
            try:
                catalog = scan_report_archive(
                    folder,
                    max_reports_per_client=100,
                    progress_cb=_progress,
                    cancel_event=cancel_event,
                )
                if not cancel_event.is_set():
                    final_catalog = merge_report_catalogs(existing, catalog) if merge_with_existing else catalog
                    save_report_catalog(final_catalog, self.profile)
                    state["catalog"] = final_catalog
                else:
                    state["catalog"] = catalog
            except Exception as err:
                state["error"] = err
            finally:
                state["done"] = True

        threading.Thread(target=_worker, daemon=True).start()

        def _poll():
            if not prog_win.winfo_exists():
                return
            status_var.set(state["label"])
            if not state["done"]:
                self.after(120, _poll)
                return
            pbar.stop()
            prog_win.destroy()
            if state["error"] is not None:
                messagebox.showerror("스캔 오류", f"성적서 폴더 스캔 중 오류가 발생했습니다:\n{state['error']}", parent=self)
                return
            if cancel_event.is_set():
                messagebox.showinfo("스캔 취소", "성적서 폴더 스캔이 취소되었습니다.", parent=self)
                return

            catalog = state["catalog"]
            stats = catalog.get("stats", {})
            xls_note = ""
            if stats.get("skipped_xls_count", 0) > 0 and not has_xls_support():
                xls_note = f"\n※ 구형 .xls 파일 {stats['skipped_xls_count']}건은 xlrd 미설치로 건너뛰었습니다."
            summary = (
                f"읽기 전용 스캔이 완료되었습니다.\n\n"
                f"- 대상 폴더: {folder}\n"
                f"- 거래처 폴더: {stats.get('client_count', 0)}개\n"
                f"- 발행대장 파싱: {stats.get('ledger_count', 0)}건\n"
                f"- 추출된 품목·사양: {stats.get('item_count', 0)}건"
                f"{xls_note}\n\n"
                "스캔된 거래처를 [거래처 마스터]에 일괄 등록할까요?\n(이미 등록된 거래처는 중복 추가되지 않습니다.)"
            )
            if messagebox.askyesno("성적서 카탈로그 스캔 완료", summary, parent=self):
                res = import_catalog_clients_to_store(catalog, profile=self.profile)
                self.refresh_all()
                self._notify_app_companies_changed()
                messagebox.showinfo(
                    "거래처 일괄 등록 완료",
                    f"신규 등록: {res['added']}개 · 기존 유지(건너뜀): {res['skipped']}개",
                    parent=self,
                )

        self.after(120, _poll)

    def _scan_selected_client_full(self):
        """Read-only background full scan of ALL Excel reports for the selected client."""
        import threading

        cid = self._selected_client_id()
        if not cid or cid not in self._clients_by_id:
            messagebox.showinfo("안내", "전수 스캔할 거래처를 좌측 목록에서 먼저 선택해 주세요.", parent=self)
            return
        client_name = str(self._clients_by_id[cid].get("name") or "").strip()
        existing = load_report_catalog(self.profile)
        root_dir = (existing.get("source_roots") or [""])[0]
        if not root_dir or not os.path.isdir(root_dir):
            default_mybox = r"N:\개인\1.5 2025 성적서"
            root_dir = default_mybox if os.path.isdir(default_mybox) else filedialog.askdirectory(
                title=f"'{client_name}' 성적서 상위 폴더 선택",
                parent=self,
            )
        if not root_dir:
            return

        cancel_event = threading.Event()
        prog_win = tk.Toplevel(self)
        prog_win.title(f"🔍 [{client_name}] 성적서 전수 스캔 중...")
        prog_win.geometry("460x145")
        prog_win.resizable(False, False)
        prog_win.transient(self.winfo_toplevel())

        ttk.Label(prog_win, text=f"거래처: {client_name} ({root_dir})", wraplength=430).pack(anchor="w", padx=14, pady=(12, 4))
        status_var = tk.StringVar(value="파일 탐색 중...")
        ttk.Label(prog_win, textvariable=status_var, foreground="#1d4ed8").pack(anchor="w", padx=14, pady=(0, 6))
        pbar = ttk.Progressbar(prog_win, mode="indeterminate")
        pbar.pack(fill="x", padx=14, pady=(0, 10))
        pbar.start(12)

        def _on_cancel():
            cancel_event.set()
            status_var.set("취소 요청됨...")

        ttk.Button(prog_win, text="취소", command=_on_cancel).pack(pady=(0, 8))
        prog_win.protocol("WM_DELETE_WINDOW", _on_cancel)

        state: dict = {"label": "파일 탐색 중...", "done": False, "catalog": None, "error": None}

        def _worker():
            try:
                updated = scan_single_client_archive(
                    root_dir,
                    client_name,
                    existing_catalog=existing,
                    progress_cb=lambda msg: state.__setitem__("label", msg),
                    cancel_event=cancel_event,
                )
                if not cancel_event.is_set():
                    save_report_catalog(updated, self.profile)
                state["catalog"] = updated
            except Exception as err:
                state["error"] = err
            finally:
                state["done"] = True

        threading.Thread(target=_worker, daemon=True).start()

        def _poll():
            if not prog_win.winfo_exists():
                return
            status_var.set(state["label"])
            if not state["done"]:
                self.after(120, _poll)
                return
            pbar.stop()
            prog_win.destroy()
            if state["error"] is not None:
                messagebox.showerror("전수 스캔 오류", str(state["error"]), parent=self)
                return
            if cancel_event.is_set():
                messagebox.showinfo("취소", "전수 스캔이 취소되었습니다.", parent=self)
                return
            st = state["catalog"].get("stats", {})
            messagebox.showinfo(
                "전수 스캔 완료",
                f"[{client_name}] 성적서 전수 스캔이 완료되었습니다.\n\n"
                f"- 스캔한 엑셀 성적서: {st.get('last_single_client_files', 0)}개\n"
                f"- 추출된 고유 품목·사양: {st.get('last_single_client_items', 0)}건\n\n"
                "이제 [비파괴검사결과서] → [📚 카탈로그에서 품목 채우기]에서 바로 사용하실 수 있습니다.",
                parent=self,
            )

        self.after(120, _poll)

    def _open_report_catalog_dialog(self):
        """Searchable viewer for scanned per-client items, materials, standards, and prefixes."""
        catalog = load_report_catalog(self.profile)
        if not catalog.get("clients") and not catalog.get("items"):
            if messagebox.askyesno(
                "카탈로그 비어 있음",
                "저장된 성적서 카탈로그가 없습니다.\n지금 기존 성적서 폴더를 읽기 전용으로 스캔할까요?",
                parent=self,
            ):
                self._scan_report_archive_folder()
                catalog = load_report_catalog(self.profile)
            if not catalog.get("clients") and not catalog.get("items"):
                return

        win = tk.Toplevel(self)
        win.title("📚 기존 성적서 품목·사양 카탈로그")
        win.geometry("1240x620")
        win.transient(self.winfo_toplevel())

        top = ttk.Frame(win, padding=8)
        top.pack(fill="x")
        client_choices = ["전체"] + sorted({
            str(it.get("client") or "").strip()
            for it in catalog.get("items", [])
            if str(it.get("client") or "").strip()
        })
        ttk.Label(top, text="거래처:").pack(side="left")
        c_var = tk.StringVar(value="전체")
        ttk.Combobox(top, textvariable=c_var, values=client_choices, width=18).pack(side="left", padx=(4, 10))
        ttk.Label(top, text="검사방법:").pack(side="left")
        m_var = tk.StringVar(value="ALL")
        ttk.Combobox(
            top,
            textvariable=m_var,
            values=("ALL", "MT", "PT", "RT", "UT", "PAUT", "PMI"),
            state="readonly",
            width=8,
        ).pack(side="left", padx=(4, 10))
        ttk.Label(top, text="검색:").pack(side="left")
        q_var = tk.StringVar()
        q_entry = ttk.Entry(top, textvariable=q_var, width=20)
        q_entry.pack(side="left", padx=(4, 8))
        include_ledger_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(top, text="발행대장 요약 포함", variable=include_ledger_var).pack(side="left")

        def _bulk_import():
            res = import_catalog_clients_to_store(catalog, profile=self.profile)
            self.refresh_all()
            self._notify_app_companies_changed()
            messagebox.showinfo(
                "거래처 일괄 등록 완료",
                f"신규 등록: {res['added']}개 · 기존 유지(건너뜀): {res['skipped']}개",
                parent=win,
            )

        ttk.Button(top, text="📥 스캔 거래처 일괄 등록", command=_bulk_import, style="Primary.TButton").pack(side="right", padx=2)

        stats = catalog.get("stats", {})
        roots = catalog.get("source_roots") or []
        roots_text = ", ".join(os.path.basename(r) or r for r in roots) if roots else "-"
        meta_text = (
            f"누적 폴더({len(roots)}): {roots_text} · "
            f"최근 스캔: {catalog.get('scanned_at', '-')} · "
            f"거래처 {stats.get('client_count', 0)}개 · "
            f"품목·사양 {stats.get('item_count', 0)}건"
        )
        ttk.Label(win, text=meta_text, foreground="#475569").pack(anchor="w", padx=10, pady=(0, 4))

        cols = (
            "corp", "client", "customer", "item", "ident",
            "material", "thickness", "method", "standard", "latest_no", "count",
        )
        frame = ttk.Frame(win, padding=(8, 0, 8, 6))
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="browse")
        headers = [
            ("corp", "법인", 70),
            ("client", "거래처", 115),
            ("customer", "발주처", 140),
            ("item", "품명/공사명", 180),
            ("ident", "확인번호/검사부품", 210),
            ("material", "재질", 95),
            ("thickness", "두께", 60),
            ("method", "방법", 55),
            ("standard", "규격", 60),
            ("latest_no", "최근 발행번호", 165),
            ("count", "건수", 50),
        ]
        for cid, text, width in headers:
            tree.heading(cid, text=text)
            tree.column(cid, width=width, anchor="center" if cid in ("corp", "method", "standard", "thickness", "count") else "w")
        yscroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        xscroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

        detail_var = tk.StringVar()
        ttk.Label(win, textvariable=detail_var, foreground="#0f172a", wraplength=1200, justify="left").pack(
            anchor="w", padx=10, pady=(0, 2),
        )
        status_var = tk.StringVar()
        ttk.Label(win, textvariable=status_var, foreground="#334155").pack(anchor="w", padx=10, pady=(0, 8))

        displayed_items = []

        def _format_ident_text(it):
            idents = [str(v).strip() for v in (it.get("ident_nos") or []) if str(v).strip()]
            if idents:
                return ", ".join(idents)
            dwg = str(it.get("dwg_no") or "").strip()
            return "" if dwg.upper() in ("", "N/A", "NA", "-") else dwg

        def _on_select(_event=None):
            sel = tree.selection()
            if not sel:
                detail_var.set("")
                return
            it = displayed_items[int(sel[0])]
            parts = []
            if it.get("project_name"):
                parts.append(f"공사명: {it['project_name']}")
            if it.get("item_name"):
                parts.append(f"품명: {it['item_name']}")
            ident_str = _format_ident_text(it)
            if ident_str:
                parts.append(f"확인번호/검사부품: {ident_str}")
            specs = [s for _, s in (it.get("item_specs") or []) if str(s or "").strip()]
            if not specs and str(it.get("size") or "").strip():
                specs = [str(it["size"]).strip()]
            if specs:
                parts.append("치수: " + ", ".join(dict.fromkeys(specs)))
            detail_var.set(" · ".join(parts))

        tree.bind("<<TreeviewSelect>>", _on_select)

        def refresh_list(*_):
            tree.delete(*tree.get_children())
            displayed_items.clear()
            detail_var.set("")
            c_sel = "" if c_var.get().strip() in ("", "전체") else c_var.get().strip()
            matched = search_catalog_items(
                catalog,
                query=q_var.get(),
                client_name=c_sel,
                method=m_var.get(),
                only_from_report=not include_ledger_var.get(),
            )
            displayed_items.extend(matched[:500])
            for idx, it in enumerate(displayed_items):
                item_label = it.get("item_name") or it.get("project_name") or ""
                if it.get("project_name") and it.get("item_name") and it["project_name"] != it["item_name"]:
                    item_label = f"{it['item_name']} ({it['project_name']})"
                tree.insert(
                    "",
                    "end",
                    iid=str(idx),
                    values=(
                        it.get("corp", ""),
                        it.get("client", ""),
                        it.get("customer", ""),
                        item_label,
                        _format_ident_text(it),
                        it.get("material", ""),
                        it.get("thickness", ""),
                        it.get("method", ""),
                        it.get("standard", ""),
                        it.get("latest_report_no", ""),
                        it.get("count", 0),
                    ),
                )
            status_var.set(f"표시: {len(displayed_items)} / 검색 결과 {len(matched)}건")

        c_var.trace_add("write", refresh_list)
        q_var.trace_add("write", refresh_list)
        m_var.trace_add("write", refresh_list)
        include_ledger_var.trace_add("write", refresh_list)
        refresh_list()
        q_entry.focus_set()

