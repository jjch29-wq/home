import json
import tkinter as tk
from tkinter import ttk
from types import SimpleNamespace

import pytest
import pandas as pd
from unittest.mock import Mock

from site_apps.central.src.services import client_contract_store as clients
from site_apps.central.src.services.smb_receivables import Ledger, totals, won
from site_apps.central.src.views import smb_receivables as ui
from site_apps.central.src.views import client_contract_tab as tab


@pytest.fixture
def profile(tmp_path, monkeypatch):
    path = tmp_path / "clients_contracts.json"
    monkeypatch.setattr(clients, "get_client_contract_store_path", lambda p: str(path))
    profile = SimpleNamespace(site_type="smb_general", path=path)
    for key in ("A", "B"):
        clients.upsert_client({"name": "업체" + key, "client_id": key}, profile=profile)
    return profile


DAY = "2027-01-01"


def test_balance_after_restart_and_corrections(profile):
    book = Ledger(profile)
    a = book.issue("A", "12-1", DAY, "110,000")
    book.issue("A", "12-2", DAY, 20000)
    book.issue("B", "12-1", DAY, 9000)
    first = book.receive(a, DAY, 35000)
    assert Ledger(profile).balances() == {"A": [130000, 35000, 95000], "B": [9000, 0, 9000]}
    last = book.receive(a, DAY, 75000)
    assert totals(book.invoices[0]) == (110000, 110000, 0)
    with pytest.raises(ValueError):
        book.cancel(a)
    book.cancel(a, last)
    book.cancel(a, first)
    book.cancel(a)
    assert Ledger(profile).balances()["A"] == [20000, 0, 20000]
    assert len(book.invoices[0]["payments"]) == 2
    with pytest.raises(ValueError):
        clients.delete_client("A", profile=profile)
    clients.upsert_client({"client_id": "A", "name": "변경"}, profile=profile)
    assert Ledger(profile).invoices == book.invoices


@pytest.mark.parametrize("invalid", ["1.5", 0, -2, "12,34", "NaN", "", True])
def test_won(invalid):
    with pytest.raises(ValueError):
        won(invalid)


def test_invalid_transactions_never_touch_disk(profile):
    book = Ledger(profile)
    uid = book.issue("A", "Invoice", DAY, 5000)
    original = profile.path.read_bytes()
    for action in (lambda: book.issue("A", " invoice ", DAY, 5000),
                   lambda: book.issue("A", "", DAY, 5000),
                   lambda: book.issue("C", "123", DAY, 5000),
                   lambda: book.receive(uid, "2027-02-30", 5000),
                   lambda: book.receive(uid, DAY, 5001)):
        with pytest.raises(ValueError):
            action()
        assert profile.path.read_bytes() == original
    assert book.balances()["A"] == [5000, 0, 5000]


def test_stale_window_and_non_smb(profile):
    stale = Ledger(profile)
    Ledger(profile).issue("A", "one", DAY, 100)
    with pytest.raises(ValueError):
        stale.issue("A", "two", DAY, 20)
    assert not stale.invoices
    stale.reload()
    assert len(stale.invoices) == 1
    with pytest.raises(ValueError):
        Ledger(SimpleNamespace(site_type="annual_contract"))


def test_damaged_history(profile):
    data = json.loads(profile.path.read_bytes())
    data["receivables"] = [None]
    profile.path.write_text(json.dumps(data))
    with pytest.raises(ValueError):
        Ledger(profile)


def test_export_prefills_total_without_recording_payment(profile, tmp_path, monkeypatch):
    frame = pd.DataFrame([{"Date": DAY, "업체명": name, "검사비": amount, "검사방법": "MT"}
                          for name, amount in (("업체A", 80000), ("업체B", 50000))])
    view = SimpleNamespace(profile=profile, main_app=SimpleNamespace(daily_usage_df=frame),
                           actual_month=Mock(), _open_receivables=Mock())
    path = tmp_path / "INV-01.xlsx"
    monkeypatch.setattr(tab.simpledialog, "askstring", lambda *args, **kwargs: "2027-01")
    monkeypatch.setattr(tab.filedialog, "asksaveasfilename", lambda **kwargs: str(path))
    monkeypatch.setattr(tab.messagebox, "askyesno", lambda *args, **kwargs: True)
    monkeypatch.setattr(tab.messagebox, "showerror", lambda title, text, **kw: pytest.fail(text))
    tab.ClientContractTab._export_smb_actual_billing(
        view, {"contract_name": "계약"}, {"name": "업체A", "client_id": "A"})
    view._open_receivables.assert_called_once_with("A", ("INV-01", 88000, "2027-01 계약"))
    assert path.exists() and not Ledger(profile).invoices


def test_tk_issue_receive_and_filter(profile, monkeypatch):
    monkeypatch.setattr(ui.messagebox, "showerror", lambda title, text, **kw: pytest.fail(text))
    root = tk.Tk()
    root.withdraw()
    try:
        win = ui.open_ledger(root, profile, "A", ("INV-01", 12000, "계약"))
        win.withdraw()
        root.update()

        def submit(amount=None):
            form = next(w for w in win.winfo_children() if isinstance(w, tk.Toplevel))
            if amount:
                entries = [w for w in form.winfo_children() if isinstance(w, ttk.Entry)]
                entries[1].insert(0, amount)
            next(w for w in form.winfo_children() if isinstance(w, ttk.Button) and w["text"] == "등록").invoke()
            root.update()

        assert not Ledger(profile).invoices
        submit()
        win.entry(payment=True)
        submit("2,000")
        assert "10,000원" in win.summary["text"]
        assert len(win.payments.get_children()) == 1
        win.entry(payment=True)
        submit("10000")
        assert win.bills.item(win.bills.selection()[0], "values")[6] == "완납"
        win.unpaid.set(True)
        win.render()
        assert not win.visible
        assert Ledger(profile).balances()["A"] == [12000, 12000, 0]
    finally:
        root.destroy()
