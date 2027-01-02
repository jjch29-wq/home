import tkinter as tk
from types import SimpleNamespace

import pandas as pd
import pytest

from site_apps.central.src.services import client_contract_store as clients
from site_apps.central.src.services.smb_dashboard import dashboard
from site_apps.central.src.services.smb_profit import save_cost
from site_apps.central.src.services.smb_receivables import Ledger
from site_apps.central.src.views import smb_dashboard as ui
from site_apps.central.src.views.monthly_usage_view import _smb_supply, _fee_cells
from site_apps.central.src.services.smb_statement_exporter import build_statement_rows


def test_monthly_cells_follow_statement_without_double_charging():
    frame = pd.DataFrame([
        dict(검사량=15, 단가=12000, 출장비=300000, 검사비=480000),
        dict(검사량=8, 단가=22000, 출장비=100000, 검사비=276000),
        dict(검사량=1, 단가=14000, 출장비=70000, 검사비=84000),
        dict(검사량=21, 단가=8000, 출장비=0, 검사비=0),
        dict(검사량=8, 단가=12000, 출장비=0, 검사비=0),
    ])
    total = frame.apply(_smb_supply, axis=1).sum()
    assert total == build_statement_rows(frame)["supply_total"] == 1104000
    assert _fee_cells(True, 634000, 470000, 0, total) == ("", "1,104,000")
    assert _smb_supply(dict(검사량=2, 단가="10,000", 출장비=3000, 일식=2000)) == 25000
    assert _smb_supply(dict(검사량=2, 단가="10,000", 출장비=3000, 일식=2000, 검사비=25000)) == 25000
    assert _fee_cells(True, 20000, 3000, 2000, 25000) == ("2,000", "25,000")


@pytest.fixture
def profile(tmp_path, monkeypatch):
    path = tmp_path / "clients_contracts.json"
    monkeypatch.setattr(clients, "get_client_contract_store_path", lambda p: str(path))
    profile = SimpleNamespace(site_type="smb_general", path=path)
    for name in ("A", "B"):
        clients.upsert_client({"name": name, "client_id": name}, profile=profile)
    book = Ledger(profile)
    uid = book.issue("A", "001", "2026-09-01", 110000)
    book.receive(uid, "2027-01-02", 40000)
    book.issue("B", "002", "2027-01-02", 90000)
    save_cost(profile, "2026-12", "A", dict(인건비=40000, 자재비=10000, 차량비=5000, 기타비=5000), "", None)
    return profile


def records():
    return pd.DataFrame([
        dict(Date="2026-12-01", 업체명="A", 검사방법="MT", 검사량=8, Unit="EA", 검사비=80000, 단가=10000),
        dict(Date="2026-12-02", 업체명="A", 검사방법="mt", 검사량="2", Unit="ea", 검사비=20000, 단가=10000),
        dict(Date="2026-12-02", 업체명="B", 검사방법="PMI", 검사량=15, Unit="Point", 검사비=30000, 단가=2000),
        dict(Date="2026-12-02", 업체명="B", 검사방법="MT", 검사량=2.5, Unit="M", 검사비=5000, 단가=2000),
        dict(Date="2027-01-02", 업체명="A", 검사방법="MT", 검사량=6, Unit="EA", 검사비=60000, 단가=10000),
        dict(Date="bad", 업체명="A", 검사방법="MT", 검사량=10, Unit="EA", 검사비=100000),
    ])


def test_scope_and_current_balance(profile):
    frame = records()
    original = frame.copy(deep=True)
    before = profile.path.read_bytes()
    result = dashboard(frame, profile, "2026", "12", "A")
    assert result["total"]["profit"] == 40000 and result["total"]["margin"] == 40
    assert result["unpaid"] == 70000
    assert result["undated"] == 1 and result["review"]["checked"] == 2
    assert result["quantities"] == [(("MT", "EA"), 10)]
    all_rows = dashboard(frame, profile, "2026", "12")
    assert all_rows["total"]["profit"] is None and all_rows["total"]["missing"] == 1
    assert all_rows["total"]["sales"] == 135000
    assert all_rows["unpaid"] == 160000 and all_rows["outstanding"][0][0] == "B"
    assert dict(all_rows["quantities"]) == {("MT", "EA"): 10, ("MT", "M"): 2.5, ("PMI", "POINT"): 15}
    pd.testing.assert_frame_equal(frame, original)
    assert profile.path.read_bytes() == before


def test_missing_and_duplicate_names(profile):
    assert dashboard(None, profile, company="미등록")["unpaid"] is None
    clients.upsert_client({"name": "A", "client_id": "C"}, profile=profile)
    Ledger(profile).issue("C", "001", "2026-11-30", 2000)
    result = dashboard(None, profile, company="A")
    assert len(result["matches"]) == 2 and result["unpaid"] == 72000
    with pytest.raises(ValueError):
        dashboard(None, SimpleNamespace(site_type="annual_contract"))


def test_no_billing_is_distinct_from_paid_in_full(profile):
    clients.upsert_client({"name": "신규", "client_id": "C"}, profile=profile)
    assert dashboard(None, profile, company="신규")["unpaid"] is None
    ledger = Ledger(profile)
    uid = ledger.issue("C", "001", "2027-01-02", 50000)
    pid = ledger.receive(uid, "2027-01-03", 50000)
    assert dashboard(None, profile, company="신규")["unpaid"] == 0
    ledger.cancel(uid, pid)
    ledger.cancel(uid)
    assert dashboard(None, profile, company="신규")["unpaid"] is None


def test_invalid_sales_keep_review_and_balances(profile):
    data = records()
    data["단가"] = "잘못된 단가"
    info = dashboard(data, profile)
    assert info["profit_error"] and not info["total"]
    assert info["review"]["issues"] and info["unpaid"] == 160000


def test_dashboard_tk_refresh_and_ledger(profile, monkeypatch):
    root = tk.Tk()
    root.withdraw()
    try:
        app = SimpleNamespace(root=root, site_profile=profile, daily_usage_df=records(),
                              cb_filter_year=tk.StringVar(root, "2026"), cb_filter_month=tk.StringVar(root, "12"),
                              cb_filter_site_monthly=tk.StringVar(root, "전체"))
        win = ui.open_dashboard(app)
        win.withdraw()
        root.update_idletasks()
        assert win.cards["현재 미수금"]["text"] == "160,000"
        assert win.cards["손익"]["text"] != "—"
        win.include_estimated.set(False)
        win.refresh()
        assert win.cards["손익"]["text"] == "—"
        win.include_estimated.set(True)
        win.refresh()
        assert [len(t.get_children()) for t in win.tables] == [2, 3, 1, 2]
        win.tables[3].selection_set("B")
        monkeypatch.setattr(ui, "open_ledger", lambda parent, prof, cid: cid)
        assert win.ledger() == "B"
        app.cb_filter_site_monthly.set("A")
        win.refresh()
        assert win.cards["손익"]["text"] == "40,000" and win.cards["이익률"]["text"] == "40.0%"
        assert win.ledger() == "A"
        app.cb_filter_month.set("13")
        win.refresh()
        assert "조회 실패" in win.alert["text"] and not win.tables[0].get_children()
        assert win.cards["손익"]["text"] == "—"
    finally:
        root.destroy()
