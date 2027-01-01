"""UI dialog for managing Central site externalized reference data.

Allows editing the welder roster (including superseded/hidden IDs) and
expected contract quantities without modifying source code.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from site_apps.central.src.reference_data import (
    DEFAULT_CONTRACT_INFO,
    DEFAULT_EXPECTED_QUANTITIES,
    DEFAULT_SUPERSEDED_WELDER_IDS,
    DEFAULT_WELDER_NAMES,
    EXPECTED_QTY_ORDER,
    load_reference_data,
    recalculate_expected_subtotals,
    reference_data_path,
    save_reference_data,
)
from site_apps.central.src.services.contract_estimate_importer import (
    apply_billing_config_update,
    export_contract_estimate_template,
    parse_contract_estimate_excel,
)


class ReferenceDataDialog(tk.Toplevel):
    """Modal dialog for editing welder names and expected quantities."""

    def __init__(
        self,
        parent,
        *,
        history_path: str | None = None,
        on_saved: Callable[[dict], None] | None = None,
    ):
        super().__init__(parent)
        self.title("중앙지사 기준자료 관리 (계약정보 · 용접사 · 예상물량)")
        self.geometry("700x560")
        self.minsize(640, 500)
        self.transient(parent)
        self.grab_set()

        self._history_path = history_path
        self._on_saved = on_saved
        self._target_path = reference_data_path(history_path)

        data = load_reference_data(history_path=history_path)
        self._contract_info: dict[str, str] = dict(data["contract_info"])
        self._welders: dict[str, str] = dict(data["welders"])
        self._superseded: set[str] = set(data["superseded_welder_ids"])
        self._expected: dict[str, str] = dict(data["expected_quantities"])

        self._contract_vars: dict[str, tk.StringVar] = {}
        self._qty_vars: dict[str, tk.StringVar] = {}
        self._pending_billing_update: dict | None = None
        self._billing_status_var = tk.StringVar(value="")
        self._build_ui()
        self._refresh_welder_tree()
        self._recalc_qty_subtotals()

        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def _build_ui(self):
        root = ttk.Frame(self, padding=10)
        root.pack(fill="both", expand=True)

        notebook = ttk.Notebook(root)
        notebook.pack(fill="both", expand=True)

        welder_tab = ttk.Frame(notebook, padding=8)
        qty_tab = ttk.Frame(notebook, padding=8)
        contract_tab = ttk.Frame(notebook, padding=10)
        notebook.add(welder_tab, text="👷 용접사 명단")
        notebook.add(qty_tab, text="📊 예상물량")
        notebook.add(contract_tab, text="📋 계약 기본 정보")

        self._build_welder_tab(welder_tab)
        self._build_qty_tab(qty_tab)
        self._build_contract_tab(contract_tab)

        # Footer
        footer = ttk.Frame(root)
        footer.pack(fill="x", pady=(8, 0))

        ttk.Label(
            footer,
            text=f"저장 위치: {self._target_path}",
            foreground="#555555",
        ).pack(side="left", fill="x", expand=True)

        ttk.Button(
            footer,
            text="취소",
            command=self.destroy,
        ).pack(side="right", padx=(4, 0))
        ttk.Button(
            footer,
            text="💾 저장 및 적용",
            command=self._save_and_close,
            style="Action.TButton",
        ).pack(side="right", padx=(4, 0))

    # ------------------------------------------------------------------
    # Tab 1: Welder Roster
    # ------------------------------------------------------------------
    def _build_welder_tab(self, parent):
        info = ttk.Label(
            parent,
            text="※ '만료(숨김)' 처리된 번호는 과거 이력·월간보고서 성명 조회는 유지되며, 신규 작업일보 드롭다운에서만 숨겨집니다.",
            foreground="#444444",
            wraplength=640,
        )
        info.pack(fill="x", pady=(0, 6))

        search_bar = ttk.Frame(parent)
        search_bar.pack(fill="x", pady=(0, 4))
        ttk.Label(search_bar, text="검색:").pack(side="left", padx=(0, 4))
        self._search_var = tk.StringVar()
        self._search_var.trace_add("write", lambda *_: self._refresh_welder_tree())
        ttk.Entry(search_bar, textvariable=self._search_var, width=26).pack(side="left")

        self._welder_count_var = tk.StringVar()
        ttk.Label(
            search_bar, textvariable=self._welder_count_var, foreground="#555555"
        ).pack(side="right")

        tree_frame = ttk.Frame(parent)
        tree_frame.pack(fill="both", expand=True)

        cols = ("welder_id", "name", "status")
        self._welder_tree = ttk.Treeview(
            tree_frame, columns=cols, show="headings", selectmode="browse"
        )
        self._welder_tree.heading("welder_id", text="용접사 번호")
        self._welder_tree.heading("name", text="성명")
        self._welder_tree.heading("status", text="상태")
        self._welder_tree.column("welder_id", width=180, anchor="center")
        self._welder_tree.column("name", width=160, anchor="center")
        self._welder_tree.column("status", width=120, anchor="center")

        yscroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self._welder_tree.yview)
        self._welder_tree.configure(yscrollcommand=yscroll.set)
        self._welder_tree.pack(side="left", fill="both", expand=True)
        yscroll.pack(side="right", fill="y")
        self._welder_tree.bind("<<TreeviewSelect>>", self._on_welder_selected)

        # Edit form
        form = ttk.LabelFrame(parent, text="용접사 추가 / 수정", padding=8)
        form.pack(fill="x", pady=(8, 0))

        ttk.Label(form, text="번호:").grid(row=0, column=0, padx=(0, 4), pady=2, sticky="w")
        self._wid_var = tk.StringVar()
        ttk.Entry(form, textvariable=self._wid_var, width=18).grid(row=0, column=1, padx=(0, 10), pady=2)

        ttk.Label(form, text="성명:").grid(row=0, column=2, padx=(0, 4), pady=2, sticky="w")
        self._wname_var = tk.StringVar()
        ttk.Entry(form, textvariable=self._wname_var, width=14).grid(row=0, column=3, padx=(0, 10), pady=2)

        self._whidden_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            form, text="만료(드롭다운 숨김)", variable=self._whidden_var
        ).grid(row=0, column=4, padx=(0, 8), pady=2)

        btn_bar = ttk.Frame(form)
        btn_bar.grid(row=1, column=0, columnspan=5, sticky="w", pady=(6, 0))
        ttk.Button(
            btn_bar, text="➕ 추가 / 수정", command=self._upsert_welder, style="Primary.TButton"
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            btn_bar, text="🔄 만료 상태 전환", command=self._toggle_selected_welder_hidden
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            btn_bar, text="🗑️ 삭제", command=self._delete_selected_welder, style="Danger.TButton"
        ).pack(side="left", padx=(0, 4))

    def _refresh_welder_tree(self):
        self._welder_tree.delete(*self._welder_tree.get_children())
        query = self._search_var.get().strip().upper()
        active_count = 0
        hidden_count = 0
        for wid in sorted(self._welders.keys()):
            name = self._welders[wid]
            is_hidden = wid in self._superseded
            if is_hidden:
                hidden_count += 1
            else:
                active_count += 1
            if query and query not in wid.upper() and query not in name.upper():
                continue
            status = "만료(숨김)" if is_hidden else "활성"
            self._welder_tree.insert("", "end", iid=wid, values=(wid, name, status))
        self._welder_count_var.set(f"전체 {len(self._welders)}명 (활성 {active_count} · 만료 {hidden_count})")

    def _on_welder_selected(self, _event=None):
        sel = self._welder_tree.selection()
        if not sel:
            return
        wid = sel[0]
        self._wid_var.set(wid)
        self._wname_var.set(self._welders.get(wid, ""))
        self._whidden_var.set(wid in self._superseded)

    def _upsert_welder(self):
        wid = self._wid_var.get().strip().upper()
        name = self._wname_var.get().strip()
        if not wid or not name:
            messagebox.showwarning("입력 확인", "용접사 번호와 성명을 모두 입력하세요.", parent=self)
            return
        self._welders[wid] = name
        if self._whidden_var.get():
            self._superseded.add(wid)
        else:
            self._superseded.discard(wid)
        self._refresh_welder_tree()
        if self._welder_tree.exists(wid):
            self._welder_tree.selection_set(wid)
            self._welder_tree.see(wid)

    def _toggle_selected_welder_hidden(self):
        sel = self._welder_tree.selection()
        if not sel:
            return
        wid = sel[0]
        if wid in self._superseded:
            self._superseded.remove(wid)
        else:
            self._superseded.add(wid)
        self._whidden_var.set(wid in self._superseded)
        self._refresh_welder_tree()
        if self._welder_tree.exists(wid):
            self._welder_tree.selection_set(wid)

    def _delete_selected_welder(self):
        sel = self._welder_tree.selection()
        if not sel:
            return
        wid = sel[0]
        name = self._welders.get(wid, "")
        if not messagebox.askyesno(
            "삭제 확인",
            f"용접사 '{name} ({wid})'을(를) 목록에서 삭제할까요?\n"
            "(과거 이력이 있는 경우 삭제 대신 '만료(숨김)'을 권장합니다.)",
            parent=self,
        ):
            return
        self._welders.pop(wid, None)
        self._superseded.discard(wid)
        self._wid_var.set("")
        self._wname_var.set("")
        self._whidden_var.set(False)
        self._refresh_welder_tree()

    # ------------------------------------------------------------------
    # Tab 2: Expected Quantities
    # ------------------------------------------------------------------
    def _build_qty_tab(self, parent):
        info = ttk.Label(
            parent,
            text="※ 단가계약 예상량을 수정하면 PAUT·RT 소계가 자동 계산되며, 작업일보 및 월간진도보고서에 즉시 반영됩니다.",
            foreground="#444444",
            wraplength=640,
        )
        info.pack(fill="x", pady=(0, 6))

        canvas_wrap = ttk.Frame(parent)
        canvas_wrap.pack(fill="both", expand=True)

        canvas = tk.Canvas(canvas_wrap, highlightthickness=0)
        yscroll = ttk.Scrollbar(canvas_wrap, orient="vertical", command=canvas.yview)
        grid_frame = ttk.Frame(canvas)
        grid_frame.bind(
            "<Configure>",
            lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.create_window((0, 0), window=grid_frame, anchor="nw")
        canvas.configure(yscrollcommand=yscroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        yscroll.pack(side="right", fill="y")

        ttk.Label(grid_frame, text="방법", font=("맑은 고딕", 9, "bold"), width=10, anchor="center").grid(row=0, column=0, padx=4, pady=3)
        ttk.Label(grid_frame, text="규격", font=("맑은 고딕", 9, "bold"), width=20, anchor="center").grid(row=0, column=1, padx=4, pady=3)
        ttk.Label(grid_frame, text="예상량", font=("맑은 고딕", 9, "bold"), width=14, anchor="center").grid(row=0, column=2, padx=4, pady=3)

        for row_idx, (method, spec) in enumerate(EXPECTED_QTY_ORDER, start=1):
            key = f"{method}_{spec}"
            is_sub = spec == "소계"
            font = ("맑은 고딕", 9, "bold") if is_sub else ("맑은 고딕", 9)

            ttk.Label(grid_frame, text=method, font=font, width=10, anchor="center").grid(row=row_idx, column=0, padx=4, pady=2)
            ttk.Label(grid_frame, text=spec, font=font, width=20, anchor="center").grid(row=row_idx, column=1, padx=4, pady=2)

            var = tk.StringVar(value=self._expected.get(key, DEFAULT_EXPECTED_QUANTITIES.get(key, "")))
            self._qty_vars[key] = var
            entry = ttk.Entry(grid_frame, textvariable=var, width=14, justify="center")
            if is_sub:
                entry.configure(state="readonly")
            else:
                var.trace_add("write", lambda *_: self._recalc_qty_subtotals())
            entry.grid(row=row_idx, column=2, padx=4, pady=2)

        btn_bar = ttk.Frame(parent)
        btn_bar.pack(fill="x", pady=(6, 0))
        ttk.Button(
            btn_bar,
            text="📥 산출내역서 엑셀 불러오기",
            command=self._import_estimate_excel,
            style="Primary.TButton",
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            btn_bar,
            text="📄 표준 양식 내보내기",
            command=self._export_estimate_template,
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            btn_bar, text="기본 예상량으로 되돌리기", command=self._reset_default_quantities
        ).pack(side="left")

        ttk.Label(
            parent,
            textvariable=self._billing_status_var,
            foreground="#1a5fb4",
        ).pack(fill="x", pady=(4, 0))

    def _recalc_qty_subtotals(self):
        raw = {key: var.get().strip() for key, var in self._qty_vars.items()}
        recomputed = recalculate_expected_subtotals(raw)
        for sub_key in ("PAUT_소계", "RT_소계"):
            if sub_key in self._qty_vars:
                self._qty_vars[sub_key].set(recomputed[sub_key])

    def _reset_default_quantities(self):
        if not messagebox.askyesno(
            "기본값 복원",
            "예상량을 기본 계약 물량으로 되돌릴까요?",
            parent=self,
        ):
            return
        for key, var in self._qty_vars.items():
            var.set(DEFAULT_EXPECTED_QUANTITIES.get(key, ""))
        self._pending_billing_update = None
        self._billing_status_var.set("")
        self._recalc_qty_subtotals()

    def _resolve_billing_config_path(self):
        from pathlib import Path
        from site_apps.central.src.runtime_config import resolve_runtime_config
        default_cfg = Path(__file__).resolve().parent.parent / "config.json"
        return str(resolve_runtime_config("config.json", str(default_cfg)))

    def _export_estimate_template(self):
        output_path = filedialog.asksaveasfilename(
            parent=self,
            title="산출내역서 표준 양식 저장",
            defaultextension=".xlsx",
            initialfile="산출내역서_표준양식.xlsx",
            filetypes=[("Excel 파일", "*.xlsx")],
        )
        if not output_path:
            return
        try:
            import json
            from pathlib import Path
            cfg_path = Path(self._resolve_billing_config_path())
            billing_cfg = {}
            if cfg_path.exists():
                billing_cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
            else:
                try:
                    from site_apps.central.src.ndt_billing_tab import DEFAULT_CONFIG
                    billing_cfg = DEFAULT_CONFIG
                except Exception:
                    billing_cfg = {}
            current_qty = {k: v.get().strip() for k, v in self._qty_vars.items()}
            export_contract_estimate_template(
                output_path,
                expected_quantities=current_qty,
                billing_config=billing_cfg,
            )
            messagebox.showinfo(
                "양식 저장 완료",
                f"산출내역서 표준 양식을 저장했습니다.\n{output_path}",
                parent=self,
            )
        except Exception as exc:
            messagebox.showerror(
                "내보내기 오류",
                f"표준 양식 저장 중 오류가 발생했습니다:\n{exc}",
                parent=self,
            )

    def _import_estimate_excel(self):
        file_path = filedialog.askopenfilename(
            parent=self,
            title="산출내역서 엑셀 선택",
            filetypes=[("Excel 파일", "*.xlsx *.xlsm"), ("모든 파일", "*.*")],
        )
        if not file_path:
            return
        try:
            parsed = parse_contract_estimate_excel(file_path)
        except Exception as exc:
            messagebox.showerror(
                "불러오기 오류",
                f"산출내역서를 읽는 중 오류가 발생했습니다:\n{exc}",
                parent=self,
            )
            return

        exp_map = parsed.get("expected_quantities") or {}
        mat_cnt = len(parsed.get("material_cost") or {})
        lab_cnt = len(parsed.get("labor_cost_day") or {}) + len(parsed.get("labor_cost_night") or {})
        preview_lines = []
        for item in (parsed.get("matched_rows") or [])[:6]:
            parts = [f"- {item['ref_key']}: 예상량 {item['qty'] or '-'}"]
            if item.get("material"):
                parts.append(f"재료비 {item['material']:,}원")
            if item.get("labor"):
                parts.append(f"노무비 {item['labor']:,}원")
            preview_lines.append(" / ".join(parts))
        if len(parsed.get("matched_rows") or []) > 6:
            preview_lines.append(f"... 외 {len(parsed['matched_rows']) - 6}건")

        summary = (
            f"시트: {parsed.get('sheet_name')}\n"
            f"인식된 예상량: {len(exp_map)}개 항목\n"
            f"인식된 단가: 재료비 {mat_cnt}건 / 노무비 {lab_cnt}건\n\n"
            + "\n".join(preview_lines)
            + "\n\n화면에 반영할까요? (하단 '저장 및 적용'을 눌러 최종 저장됩니다.)"
        )
        if not messagebox.askyesno("산출내역서 불러오기 확인", summary, parent=self):
            return

        for key, val in exp_map.items():
            if key in self._qty_vars:
                self._qty_vars[key].set(str(val))
        self._recalc_qty_subtotals()
        self._pending_billing_update = parsed
        if mat_cnt or lab_cnt:
            self._billing_status_var.set(
                f"✔ 엑셀 단가(재료비 {mat_cnt}건·노무비 {lab_cnt}건) 대기 중 — '저장 및 적용' 시 기성 단가에도 함께 반영됩니다."
            )
        else:
            self._billing_status_var.set(
                f"✔ 엑셀 예상량 {len(exp_map)}건 반영 대기 중 — '저장 및 적용'을 눌러 저장하세요."
            )

    # ------------------------------------------------------------------
    # Tab 3: Contract Info
    # ------------------------------------------------------------------
    def _build_contract_tab(self, parent):
        info = ttk.Label(
            parent,
            text="※ 연도 변경이나 타 지사 단가계약으로 전환할 때 계약명·지사명·문서번호를 수정하면 월간진도보고서에 자동 반영됩니다.",
            foreground="#444444",
            wraplength=640,
        )
        info.pack(fill="x", pady=(0, 12))

        form = ttk.LabelFrame(parent, text="계약 및 보고서 기본 정보", padding=12)
        form.pack(fill="x")

        fields = (
            ("contract_name", "계약명", 54),
            ("branch_name", "지사명", 24),
            ("client_name", "발주처", 30),
            ("doc_num", "기본 문서번호", 34),
        )
        for row_idx, (key, label, width) in enumerate(fields):
            ttk.Label(form, text=f"{label}:", width=14, anchor="e").grid(
                row=row_idx, column=0, padx=(0, 8), pady=6, sticky="e"
            )
            var = tk.StringVar(
                value=self._contract_info.get(key, DEFAULT_CONTRACT_INFO[key])
            )
            self._contract_vars[key] = var
            ttk.Entry(form, textvariable=var, width=width).grid(
                row=row_idx, column=1, pady=6, sticky="w"
            )

        btn_bar = ttk.Frame(parent)
        btn_bar.pack(fill="x", pady=(10, 0))
        ttk.Button(
            btn_bar, text="기본 계약정보로 되돌리기", command=self._reset_default_contract
        ).pack(side="left")

    def _reset_default_contract(self):
        if not messagebox.askyesno(
            "기본값 복원",
            "계약 기본 정보를 2026년 중앙지사 기본값으로 되돌릴까요?",
            parent=self,
        ):
            return
        for key, var in self._contract_vars.items():
            var.set(DEFAULT_CONTRACT_INFO.get(key, ""))

    # ------------------------------------------------------------------
    # Save
    # ------------------------------------------------------------------
    def _save_and_close(self):
        if not self._welders:
            messagebox.showwarning("저장 불가", "용접사 명단은 최소 1명 이상이어야 합니다.", parent=self)
            return

        contract_payload: dict[str, str] = {}
        for key, var in self._contract_vars.items():
            val = var.get().strip()
            if not val:
                messagebox.showwarning("입력 확인", "계약 기본 정보 항목을 모두 입력하세요.", parent=self)
                return
            contract_payload[key] = val

        expected_payload: dict[str, str] = {}
        for key, var in self._qty_vars.items():
            raw = var.get().replace(",", "").strip()
            if raw:
                try:
                    float(raw)
                except ValueError:
                    messagebox.showwarning(
                        "입력 확인",
                        f"예상량 '{key}' 항목에 올바른 숫자를 입력하세요: {raw}",
                        parent=self,
                    )
                    return
                expected_payload[key] = raw

        payload = {
            "contract_info": contract_payload,
            "welders": dict(self._welders),
            "superseded_welder_ids": sorted(self._superseded),
            "expected_quantities": expected_payload,
        }
        try:
            saved = save_reference_data(payload, history_path=self._history_path)
        except Exception as exc:
            messagebox.showerror("저장 오류", f"기준자료 저장 중 오류가 발생했습니다:\n{exc}", parent=self)
            return

        billing_msg = ""
        if self._pending_billing_update is not None:
            try:
                billing_payload = dict(self._pending_billing_update)
                billing_payload["expected_quantities"] = saved.get("expected_quantities", {})
                apply_billing_config_update(
                    self._resolve_billing_config_path(),
                    billing_payload,
                )
                billing_msg = "\n(기성 단가·계약물량 설정도 함께 갱신되었습니다.)"
            except Exception as exc:
                messagebox.showwarning(
                    "기성 단가 반영 주의",
                    f"기준자료는 저장되었으나 기성 config.json 갱신 중 오류가 발생했습니다:\n{exc}",
                    parent=self,
                )

        if self._on_saved is not None:
            self._on_saved(saved)
        messagebox.showinfo("저장 완료", f"기준자료가 저장되어 즉시 반영되었습니다.{billing_msg}", parent=self)
        self.destroy()

