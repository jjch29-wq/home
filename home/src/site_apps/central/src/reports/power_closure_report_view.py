"""Preview and export a registered Shinincheon completion report."""
import json
from datetime import date
from tkinter import StringVar, Toplevel, filedialog, messagebox, ttk

from site_apps.central.src.reports.ut_report_view import _make_table
from site_apps.central.src.services.power_closure_report import (
    METHODS, MODE, NEW_SCOPES, closure_draft, confirm_closure, load_reports, write_report,
)
from site_apps.central.src.services.template_library import resolve_template


def build_closure_report_tab(parent, profile):
    frame = ttk.Frame(parent, padding=10)
    frame.pack(fill="both", expand=True)
    toolbar = ttk.Frame(frame)
    toolbar.pack(fill="x", pady=(0, 5))
    scope = StringVar(parent)
    status = StringVar(parent)
    ttk.Label(toolbar, text="준공 호기").pack(side="left", padx=(0, 5))
    picker = ttk.Combobox(toolbar, textvariable=scope, state="readonly", width=10)
    picker.pack(side="left")
    ttk.Label(frame, textvariable=status, wraplength=880).pack(fill="x", pady=5)
    table = _make_table(frame, {"method": "검사방법", "design": "설계량", "actual": "준공 수량",
                                "unit": "단위", "rate": "정산 근거 단가", "change": "증감액"})
    reports = {}

    def refresh(_event=None):
        table.delete(*table.get_children())
        try:
            reports.clear()
            reports.update(load_reports(profile))
            template = resolve_template(MODE, profile=profile)
        except (OSError, ValueError) as error:
            status.set(str(error))
            return
        picker["values"] = tuple(sorted(set(reports) | set(NEW_SCOPES)))
        if not scope.get():
            scope.set("2CC")
        pending = scope.get() not in reports
        confirm_button.configure(state="normal" if pending else "disabled")
        export_button.configure(state="disabled" if pending or not template else "normal")
        if pending:
            status.set(f"{scope.get()} · 준공 정산 확정 대기")
            return
        closure, cells = reports[scope.get()]
        for row, method in enumerate(METHODS, 27):
            table.insert("", "end", values=(method, cells[f"C{row}"], closure["quantities"][method],
                                           "본" if method == "ECT" else "m",
                                           f"{cells[f'K{row}']:,}", f"{cells[f'F{row}']:,}"))
        label = template["filename"] if template else "등록 양식 없음"
        status.set(f"{closure['contract_no']} · {label} · 금회지불액 {closure['total']:,}원\n"
                   f"{closure.get('quantity_note') or closure.get('source', '')}")

    def open_confirmation():
        from site_apps.central.src.power_billing_view import design_path
        from site_apps.central.src.services.client_contract_store import load_client_contract_store

        target_scope = scope.get()
        if target_scope not in NEW_SCOPES or target_scope in reports:
            return
        try:
            section = json.loads(design_path(profile).read_text(encoding="utf-8"))["sections"][target_scope]
            contract_no = reports["2CC"][0]["contract_no"]
            contracts = {
                f"{contract['contract_name']} [{contract['contract_id']}]": contract
                for contract in load_client_contract_store(profile, strict=True)["contracts"]
                if contract.get("contract_type") == "annual_unit" and contract_no in contract["contract_name"]
            }
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror("준공 정산 확정", str(error), parent=parent)
            return
        dialog = Toplevel(parent)
        dialog.title(f"{target_scope} 준공 정산 확정")
        dialog.transient(parent.winfo_toplevel())
        dialog.grab_set()
        body = ttk.Frame(dialog, padding=12)
        body.pack(fill="both", expand=True)
        fields = {}

        def field(key, row, col, value="", width=18):
            variable = fields[key] = StringVar(dialog, value=str(value))
            ttk.Entry(body, textvariable=variable, width=width).grid(row=row, column=col, padx=4, pady=3, sticky="ew")

        for line, (key, label) in enumerate((("B11", "계약준공일"), ("B13", "실준공일"), ("B17", "준공검사일"))):
            ttk.Label(body, text=f"{label} (YYYY-MM-DD)").grid(row=line, column=0, columnspan=2, sticky="w")
            field(key, line, 2)
        for col, label in enumerate(("정산 항목", "공급가액", "부가세")):
            ttk.Label(body, text=label).grid(row=3, column=col)
        for line, (excel_row, label) in enumerate(((7, "계약금액"), (8, "정산 증감액"), (13, "전회 지급 누계")), 4):
            ttk.Label(body, text=label).grid(row=line, column=0, sticky="w")
            field(f"F{excel_row}", line, 1)
            field(f"G{excel_row}", line, 2)
        for col, label in enumerate(("검사방법", "설계량", "준공 인정 수량", "계약단가", "승인 증감액", "일보 환산누계", "계약수량")):
            ttk.Label(body, text=label).grid(row=7, column=col)
        diary_totals, contract_quantities = {}, {}
        for line, method in enumerate(METHODS, 8):
            excel_row = line + 19
            ttk.Label(body, text=f"{method} ({'본' if method == 'ECT' else 'm'})").grid(row=line, column=0, sticky="w")
            field(f"C{excel_row}", line, 1, f"{section['qty'][method]:.9f}".rstrip("0").rstrip("."))
            for col, column in enumerate("DKF", 2):
                field(f"{column}{excel_row}", line, col)
            diary_totals[method], contract_quantities[method] = StringVar(dialog), StringVar(dialog)
            ttk.Label(body, textvariable=diary_totals[method]).grid(row=line, column=5)
            ttk.Label(body, textvariable=contract_quantities[method]).grid(row=line, column=6)
        ttk.Label(body, text="손해배상공제료 증감액").grid(row=12, column=0, columnspan=2, sticky="w")
        field("F31", 12, 2)
        approval = StringVar(dialog)
        ttk.Label(body, text="승인 문서번호 / 근거").grid(row=13, column=0, sticky="w")
        ttk.Entry(body, textvariable=approval).grid(row=13, column=1, columnspan=4, sticky="ew", padx=4)
        cutoff = StringVar(dialog, value=date.today().isoformat())
        selected_contract = StringVar(dialog, value=next(iter(contracts)) if len(contracts) == 1 else "")
        draft_status = StringVar(dialog)
        ttk.Label(body, text="일보 기준일").grid(row=14, column=0, sticky="w")
        ttk.Entry(body, textvariable=cutoff, width=14).grid(row=14, column=1, sticky="ew", padx=4)
        ttk.Combobox(body, state="readonly", values=tuple(contracts), textvariable=selected_contract, width=42).grid(
            row=14, column=2, columnspan=3, sticky="ew", padx=4)
        ttk.Label(body, textvariable=draft_status, wraplength=875).grid(row=15, column=0, columnspan=7, sticky="w", pady=4)

        def load_draft():
            contract = contracts.get(selected_contract.get())
            if contract is None:
                messagebox.showwarning("일보 누계", f"{contract_no} 확정 계약을 등록하거나 선택하세요.", parent=dialog)
                return
            try:
                draft, count, skipped, unclassified, pending = closure_draft(
                    profile, target_scope, date.fromisoformat(cutoff.get().strip()), contract)
            except (OSError, ValueError, KeyError, ArithmeticError) as error:
                messagebox.showwarning("일보 누계", str(error), parent=dialog)
                return
            if any(fields[f"{col}{row}"].get().strip() for row in range(27, 31) for col in "DKF"):
                if not messagebox.askyesno("일보 누계", "입력된 인정 수량·단가·증감액을 누계 초안으로 바꿀까요?", parent=dialog):
                    return
            missing = []
            for row, method in enumerate(METHODS, 27):
                entry = draft[method]
                diary_totals[method].set(entry["quantity"])
                contract_quantities[method].set(entry.get("contract_qty", "미등록"))
                fields[f"D{row}"].set(entry["quantity"])
                fields[f"K{row}"].set(entry.get("rate", ""))
                fields[f"F{row}"].set(entry.get("change", ""))
                if "rate" not in entry:
                    missing.append(method)
            notes = [f"집계 {count}건 · 검사완료 전 {skipped}건 · 호기 미지정 {unclassified}건 · 확인 필요 {len(pending)}건"]
            if pending:
                notes.append(" | ".join(f"{row['day']} {row.get('code') or row.get('item', '')} {row['reason']}" for row in pending[:5]))
            if missing:
                notes.append("계약단가 미등록 " + ", ".join(missing))
            draft_status.set("\n".join(notes))

        ttk.Button(body, text="일보 누계 불러오기", command=load_draft).grid(row=14, column=5, columnspan=2, sticky="w")

        def submit():
            if not messagebox.askyesno("준공 확정", f"{target_scope}의 준공 정산을 확정하고 해당 호기를 마감할까요?", parent=dialog):
                return
            try:
                confirm_closure(profile, target_scope, {key: value.get() for key, value in fields.items()}, approval.get())
            except (OSError, ValueError, KeyError) as error:
                messagebox.showerror("준공 정산 확정", str(error), parent=dialog)
                return
            dialog.destroy()
            refresh()

        ttk.Button(body, text="준공 확정", command=submit).grid(row=16, column=6, pady=(8, 0), sticky="e")

    def export():
        refresh()
        if scope.get() not in reports:
            return
        template = resolve_template(MODE, profile=profile)
        if not template:
            messagebox.showwarning("준공검사 보고서", "거래처·계약 관리에서 CLOSURE 양식을 등록하세요.", parent=parent)
            return
        closure, cells = reports[scope.get()]
        if closure.get("quantity_note") and not messagebox.askokcancel(
                "준공 원본 수량 확인", f"{closure['quantity_note']}\n준공검사 보고서의 수량으로 사본을 저장할까요?", parent=parent):
            return
        target = filedialog.asksaveasfilename(parent=parent, initialfile=f"준공검사 보고서_{scope.get()}.xlsx",
                                              defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if target:
            try:
                write_report(template["path"], target, closure, cells)
            except (OSError, ValueError, KeyError) as error:
                messagebox.showerror("준공검사 보고서", str(error), parent=parent)
            else:
                status.set(f"준공검사 보고서 저장 · {target}")

    ttk.Button(toolbar, text="새로고침", command=refresh).pack(side="left", padx=5)
    confirm_button = ttk.Button(toolbar, text="준공 정산 확정", command=open_confirmation)
    confirm_button.pack(side="left", padx=(0, 5))
    export_button = ttk.Button(toolbar, text="준공보고서 엑셀 발행", command=export)
    export_button.pack(side="left")
    picker.bind("<<ComboboxSelected>>", refresh)
    refresh()
