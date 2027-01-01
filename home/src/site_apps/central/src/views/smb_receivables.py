"""Client balances, invoices and individual receipts for the SMB profile."""
from datetime import date
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.smb_receivables import Ledger, totals, won


def open_ledger(parent, profile, client_id=None, preset=None):
    try:
        ledger = Ledger(profile)
    except (ValueError, OSError) as exc:
        messagebox.showerror("청구 내역 조회 오류", str(exc), parent=parent)
        return
    window = LedgerWindow(parent, ledger, client_id)
    if preset and client_id in window.names:
        window.after_idle(lambda: window.entry(preset=preset))
    return window


def _table(parent, columns, height):
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True)
    tree = ttk.Treeview(frame, show="headings", selectmode="browse", height=height,
                        columns=[title for title, _ in columns])
    for title, width in columns:
        tree.heading(title, text=title)
        tree.column(title, width=width, minwidth=width,
                    anchor="e" if title.endswith("액") or title == "미수금" else "w")
    y = ttk.Scrollbar(frame, command=tree.yview)
    x = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
    x.pack(side="bottom", fill="x")
    y.pack(side="right", fill="y")
    tree.pack(fill="both", expand=True)
    return tree


class LedgerWindow(tk.Toplevel):
    def __init__(self, parent, ledger, client_id):
        super().__init__(parent)
        self.ledger = ledger
        self.title("청구·수금 관리  |  중소업체")
        self.transient(parent.winfo_toplevel())
        self.geometry(f"{min(1160, self.winfo_screenwidth()-60)}x{min(680, self.winfo_screenheight()-90)}")
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        bar = ttk.Frame(body)
        bar.pack(fill="x")
        ttk.Label(bar, text="거래처").pack(side="left")
        self.combo = ttk.Combobox(bar, state="readonly", width=44)
        self.combo.pack(side="left", padx=6)
        self.combo.bind("<<ComboboxSelected>>", lambda e: self.render())
        self.unpaid = tk.BooleanVar(self)
        ttk.Checkbutton(bar, text="미수 건만", variable=self.unpaid, command=self.render).pack(side="left")
        ttk.Button(bar, text="새로고침", command=self.refresh).pack(side="right")
        ttk.Button(bar, text="+ 청구 등록", command=self.entry, style="Primary.TButton").pack(side="right", padx=5)
        self.summary = ttk.Label(body, font=("맑은 고딕", 12, "bold"), foreground="#12578A")
        self.summary.pack(anchor="w", pady=10)
        self.bills = _table(body, [("청구일", 95), ("거래처", 140), ("청구번호", 180),
                                   ("청구액", 106), ("입금액", 106), ("미수금", 106),
                                   ("상태", 80), ("메모", 190)], 9)
        self.bills.tag_configure("취소", foreground="#777777")
        self.bills.tag_configure("부분입금", foreground="#995000")
        self.bills.bind("<<TreeviewSelect>>", lambda e: self.show_payments())
        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=8)
        self.detail = ttk.Label(actions)
        self.detail.pack(side="left")
        for label, command in (("청구 취소", self.cancel), ("입금 취소", lambda: self.cancel(True)),
                               ("+ 입금 등록", lambda: self.entry(payment=True))):
            ttk.Button(actions, text=label, command=command).pack(side="right", padx=3)
        self.payments = _table(body, [("입금일", 110), ("입금액", 145), ("상태", 90), ("메모", 390)], 5)
        self.payments.tag_configure("취소", foreground="#777777")
        ttk.Label(body, text="취소 이력은 합계에서 제외됩니다. 미수 건만 표시해도 상단 합계는 선택 거래처 전체 기준입니다.").pack(
            anchor="w", pady=(8, 0))
        self.configure_clients(client_id)

    def configure_clients(self, cid):
        self.names = {c["client_id"]: str(c.get("name") or c["client_id"]) for c in self.ledger.store["clients"]}
        balances = self.ledger.balances()
        self.ids = [None] + sorted(self.names, key=lambda k: (-balances.get(k, [0]*3)[2], self.names[k]))
        self.combo["values"] = ["전체 거래처"] + [
            f"{self.names[k]}  ·  미수 {balances[k][2]:,}원  ·  {k}" if k in balances
            else f"{self.names[k]}  ·  청구 내역 없음  ·  {k}" for k in self.ids[1:]]
        self.combo.current(self.ids.index(cid) if cid in self.ids else 0)
        self.render()

    def client(self):
        return self.ids[self.combo.current()]

    def refresh(self):
        try:
            self.ledger.reload()
        except (ValueError, OSError) as exc:
            messagebox.showerror("조회 오류", str(exc), parent=self)
            return
        self.configure_clients(self.client())

    def render(self):
        cid = self.client()
        self.bills.delete(*self.bills.get_children())
        self.visible = {}
        billed = paid = 0
        for bill in sorted(reversed(self.ledger.invoices), key=lambda b: b["date"], reverse=True):
            if cid and bill["client_id"] != cid:
                continue
            amount, received, balance = totals(bill)
            billed += amount
            paid += received
            if self.unpaid.get() and not balance:
                continue
            state = "취소" if bill.get("void") else "완납" if not balance else "부분입금" if received else "미수"
            self.visible[bill["id"]] = bill
            self.bills.insert("", "end", iid=bill["id"], tags=(state,), values=(
                bill["date"], self.names[bill["client_id"]], bill["number"], f"{bill['amount']:,}",
                f"{received:,}", f"{balance:,}", state, bill.get("memo", "")))
        self.summary.configure(text=(f"청구 {billed:,}원      입금 {paid:,}원      미수금 {billed-paid:,}원"
                                    if billed else "유효한 청구 내역 없음 · 미수금 미산정"))
        if self.visible:
            self.bills.selection_set(next(iter(self.visible)))
        self.show_payments()

    def selected(self):
        selection = self.bills.selection()
        return self.visible.get(selection[0]) if selection else None

    def show_payments(self):
        self.payments.delete(*self.payments.get_children())
        bill = self.selected()
        self.detail.configure(text="입금 이력" if not bill else f"입금 이력  ·  {bill['number']}", width=40)
        if bill:
            for p in bill["payments"]:
                state = "취소" if p.get("void") else "입금"
                self.payments.insert("", "end", iid=p["id"], tags=(state,),
                                     values=(p["date"], f"{p['amount']:,}", state, p.get("memo", "")))

    def cancel(self, payment=False):
        bill = self.selected()
        if not bill or bill.get("void"):
            return messagebox.showinfo("청구 선택", "유효한 청구 건을 선택하세요.", parent=self)
        pid = None
        target = f"청구 {bill['amount']:,}원"
        if payment:
            selected = self.payments.selection()
            p = next((p for p in bill["payments"] if p["id"] in selected and not p.get("void")), None)
            if not p:
                return messagebox.showinfo("입금 선택", "취소할 입금을 선택하세요.", parent=self)
            pid = p["id"]
            target = f"{p['date']} 입금 {p['amount']:,}원"
        if messagebox.askyesno("취소 확인", f"{self.names[bill['client_id']]} · {bill['number']}\n{target}을 취소할까요?",
                               parent=self, default="no"):
            try:
                self.ledger.cancel(bill["id"], pid)
            except (ValueError, OSError) as exc:
                return messagebox.showerror("취소 오류", str(exc), parent=self)
            self.after_save(bill["id"])

    def after_save(self, uid):
        self.configure_clients(self.client())
        if uid in self.visible:
            self.bills.selection_set(uid)
            self.bills.see(uid)
            self.show_payments()

    def entry(self, payment=False, preset=None):
        bill = self.selected() if payment else None
        if payment and (not bill or not totals(bill)[2]):
            return messagebox.showinfo("입금 등록", "미수금이 있는 청구 건을 선택하세요.", parent=self)
        cid = bill["client_id"] if payment else self.client()
        if not cid:
            return messagebox.showinfo("거래처 선택", "상단에서 청구할 거래처를 선택하세요.", parent=self)
        form = tk.Toplevel(self)
        form.transient(self)
        form.title("입금 등록" if payment else "청구 등록")
        title = self.names[cid] + (f" · {bill['number']} · 미수 {totals(bill)[2]:,}원" if payment else "")
        ttk.Label(form, text=title, wraplength=430).grid(row=0, columnspan=2, padx=12, pady=10)
        number, amount, memo = preset or ("", "", "")
        fields = [("날짜", date.today().isoformat()), ("입금액" if payment else "총 청구액 (세금 포함)", amount),
                  ("메모", memo)]
        if not payment:
            fields.insert(0, ("청구번호", number))
        entries = []
        for i, (label, value) in enumerate(fields, 1):
            ttk.Label(form, text=label).grid(row=i, column=0, padx=10, sticky="w")
            widget = ttk.Entry(form, width=36)
            widget.insert(0, value)
            widget.grid(row=i, column=1, padx=10, pady=4)
            entries.append(widget)

        def save():
            day, raw, note = [widget.get().strip() for widget in entries[-3:]]
            try:
                value = won(raw)
                if payment:
                    if any(p["amount"] == value and p["date"] == day and not p.get("void")
                           for p in bill["payments"]) and not messagebox.askyesno(
                               "입금 중복 확인", "같은 날 같은 금액의 입금이 있습니다. 별도 입금인가요?",
                               parent=form, default="no"):
                        return
                    uid = bill["id"]
                    self.ledger.receive(uid, day, value, note)
                else:
                    uid = self.ledger.issue(cid, entries[0].get(), day, value, note)
            except (ValueError, OSError) as exc:
                return messagebox.showerror("등록 오류", str(exc), parent=form)
            form.destroy()
            self.after_save(uid)

        ttk.Button(form, text="등록", command=save).grid(row=6, column=1, pady=12, padx=10, sticky="e")
        ttk.Button(form, text="닫기", command=form.destroy).grid(row=6, column=0, pady=12)
        form.bind("<Escape>", lambda e: form.destroy())
        form.grab_set()
        entries[1 if payment else 0].focus_set()
