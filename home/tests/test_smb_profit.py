from types import SimpleNamespace
import tkinter as tk
from tkinter import ttk

import pandas as pd
import pytest

from site_apps.central.src.services import client_contract_store as clients
from site_apps.central.src.services.smb_profit import COSTS, analyze, money, save_cost, summarize
from site_apps.central.src.services.smb_receivables import Ledger
from site_apps.central.src.services.smb_statement_exporter import build_statement_rows
from site_apps.central.src.views import smb_profit as ui


def records():
    return pd.DataFrame([
        dict(Date="2026-12-01", 업체명="A", 검사비=100000, 검사량=2, 단가=40000, 출장비=20000, 인건비=1000),
        dict(Date="2026-12-02", 업체명="A", 검사비=0, 검사량=2, 단가="10,000", 일식=5000),
        dict(Date="2026-12-02", 업체명="B", 검사비=50000),
        dict(Date="2027-01-01", 업체명="A", 검사비=10000),
        dict(Date="bad", 업체명="B", 검사비=999),
    ])


def costs(amount=0):
    return dict(zip(COSTS, (amount, 0, 0, 0)))


def test_statement_totals_months_companies_and_missing():
    data = records()
    before = data.copy(deep=True)
    store = {"monthly_costs": [
        dict(period="2026-12", company="A", **costs(75000)),
        dict(period="2027-01", company="A", **costs(20000)),
        dict(period="2027-02", company="A", **costs(5000)),
    ]}
    rows, undated = analyze(data, store)
    assert undated == 1
    assert summarize(rows)[0]["profit"] is None
    a, b = summarize(rows, "company")
    assert (a["sales"], a["profit"], a["expense"]) == (135000, 35000, 100000)
    assert b["margin"] is None and b["missing"] == 1
    dec, jan, feb = summarize(rows, "period")
    assert dec["profit"] is None and jan["margin"] == -100
    assert feb["profit"] == -5000 and feb["margin"] is None
    selected, excluded = analyze(data, store, "2026", "12", "A")
    assert not excluded
    assert selected[0]["sales"] == build_statement_rows(data, year=2026, month=12, company="A")["supply_total"]
    assert summarize(selected)[0]["margin"] == 40
    pd.testing.assert_frame_equal(before, data)


def test_unassigned_and_invalid_sales():
    rows, _ = analyze(pd.DataFrame([dict(Date="2027-01-01", 발주처="X", 검사비=200)]), {})
    assert rows[0]["company"] == "" and rows[0]["missing"]
    assert analyze(records(), {}, "2020", "12", "A")[0] == []
    only_costs = {"monthly_costs": [dict(period="2020-12", company="A", **costs(5000))]}
    rows, _ = analyze(records(), only_costs, "2020", "12", "A")
    assert summarize(rows)[0]["profit"] == -5000
    with pytest.raises(ValueError):
        analyze(pd.DataFrame([dict(Date="2027-01-01", 업체명="A", 단가="bad")]), {})
    with pytest.raises(ValueError):
        analyze(None, {"monthly_costs": [{}]})


@pytest.mark.parametrize("bad", ["", -1, "1.5", "1,23", True])
def test_require_explicit_won(bad):
    with pytest.raises(ValueError):
        money(bad)


@pytest.fixture
def profile(tmp_path, monkeypatch):
    profile = SimpleNamespace(site_type="smb_general")
    monkeypatch.setattr(clients, "get_client_contract_store_path", lambda p: str(tmp_path / "clients.json"))
    clients.upsert_client(dict(name="A", client_id="1"), profile=profile)
    return profile


def test_snapshot_conflict_reset_and_receivable_preserved(profile):
    book = Ledger(profile)
    book.issue("1", "INV", "2026-12-01", 137500)
    save_cost(profile, "2026-12", "A", costs(), "없음", None)
    rows, _ = analyze(records(), Ledger(profile).store, "2026", "12", "A")
    assert summarize(rows)[0]["profit"] == 125000
    with pytest.raises(ValueError):
        save_cost(profile, "2026-12", "A", costs(100), "", None)
    save_cost(profile, "2026-12", "A", None, "", rows[0]["cost"])
    latest = Ledger(profile)
    assert latest.invoices == book.invoices and not latest.store["monthly_costs"]
    with pytest.raises(ValueError):
        save_cost(SimpleNamespace(site_type="annual_contract"), "2026-12", "A", costs(), "", None)


def test_tk_monthly_cost_entry(profile, monkeypatch):
    root = tk.Tk()
    root.withdraw()
    monkeypatch.setattr(ui.messagebox, "showerror", lambda title, text, **kw: pytest.fail(text))
    try:
        app = SimpleNamespace(root=root, site_profile=profile, daily_usage_df=records(),
                              cb_filter_year=tk.StringVar(root, "2026"), cb_filter_month=tk.StringVar(root, "12"),
                              cb_filter_site_monthly=tk.StringVar(root, "A"))
        win = ui.open_profit(app)
        win.withdraw()
        win.tree.selection_set("0")
        win.edit()
        form = next(w for w in win.winfo_children() if isinstance(w, tk.Toplevel))
        widgets = form.winfo_children()[0].winfo_children()
        entries = [w for w in widgets if type(w) is ttk.Entry]
        for w, value in zip(entries[1:], ("50,000", "15000", "8000", "2000", "확인")):
            w.insert(0, value)
        next(w for w in widgets if isinstance(w, ttk.Button) and w["text"] == "저장").invoke()
        assert "40.0%" in win.summary["text"]
        for mode in ("월별", "업체별"):
            win.mode.set(mode)
            win.render()
            assert win.tree.item("0", "values")[8] == "50,000"
    finally:
        root.destroy()
