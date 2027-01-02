from datetime import date
from types import SimpleNamespace
from unittest.mock import Mock

import pandas as pd
import pytest

from site_apps.central.src.power_inspection_log import save_rows
from site_apps.central.src.services import power_daily_profit as pnl
from site_apps.central.src.services.smb_budget import calculate


START = date(2026, 12, 2)
END = date(2026, 12, 3)
PROFILE = SimpleNamespace(profile_id="sinincheon", work_site_name="신인천")


def entry(key, day=START, fee=100):
    return dict(Site="신인천", Date=day, ClientRequestID=pnl.PREFIX + key,
                검사비=fee, 단가=100, 출장비=10, OT=42000, EntryTime="2026-12-02 12:00")


def claim():
    return dict(round_no=1, supply=104, insurance=2, expense=1, vat=10, total=114,
                lines=[dict(scope="1CC", method="MT", quantity="2", amount=101)],
                sources=[dict(scope="1CC", method="MT", day=day.isoformat(), id=key, quantity="1")
                         for key, day in (("a", START), ("b", END))])


@pytest.fixture
def data(tmp_path, monkeypatch):
    monkeypatch.setattr(pnl, "get_profile_data_dir", lambda p: tmp_path)
    save_rows(tmp_path / "power_claims_x.json", [claim()])
    return pd.DataFrame([entry("a"), entry("c"), entry("b", END), dict(entry("d"), Site="다른 현장")])


def test_partial_claim_and_work_day_allocation(data):
    data["User"] = "김"
    data["WorkTime"] = "09:00~23:00"
    data["OT"] = 21000
    daily = pnl.daily_statement(PROFILE, data, START, END, 201)
    assert daily[START]["overtime"] == daily[END]["overtime"] == 21000
    assert daily[START]["fees"] == 200
    assert daily[START]["approved"] == 51 and daily[END]["approved"] == 50
    assert daily[START]["profit"] == 99 and daily[END]["profit"] == 0
    assert sum(d["cost"] for d in daily.values()) == 201
    assert sum(d["profit"] for d in daily.values()) == 300 - 201
    assert pnl.daily_statement(PROFILE, data, END, END)[END]["approved"] == 50


def test_claim_without_usage_and_no_auto_cost(data):
    daily = pnl.daily_statement(PROFILE, data.iloc[:2], START, END)
    assert daily[END]["missing"] == 50 and daily[END]["fees"] == 0
    assert daily[END]["profit"] is None and daily[START]["cost"] is None


def test_bad_links(data):
    data.loc[2, "Date"] = START
    with pytest.raises(ValueError, match="작업일"):
        pnl.daily_statement(PROFILE, data, START, END)
    data.loc[2, "ClientRequestID"] = pnl.PREFIX + "a"
    with pytest.raises(ValueError, match="중복"):
        pnl.daily_statement(PROFILE, data, START, END)


def test_unpriced(data):
    data.loc[0, "단가"] = 0
    assert pnl.daily_statement(PROFILE, data, START, END)[START]["unpriced"] == 1
    with pytest.raises(ValueError, match="단가"):
        pnl.daily_statement(PROFILE, data, START, END, 100)


def test_claim_totals():
    invalid = claim()
    invalid["supply"] = 114
    with pytest.raises(ValueError, match="공급가액"):
        pnl.claim_allocations(invalid)
    invalid = claim()
    invalid["sources"].pop()
    with pytest.raises(ValueError, match="물량"):
        pnl.claim_allocations(invalid)


def test_profit_window(data, monkeypatch):
    import tkinter as tk
    from tkinter import ttk
    from site_apps.central.src.views import power_daily_profit as view
    try:
        root = tk.Tk()
    except tk.TclError as error:
        pytest.skip(str(error))
    root.withdraw()
    try:
        monkeypatch.setattr(view.messagebox, "showwarning", lambda _, msg, **kw: pytest.fail(msg))
        app = SimpleNamespace(root=root, site_profile=PROFILE, daily_usage_df=data,
                              cb_budget_site=Mock(), budget_view_start=Mock(), budget_view_end=Mock())
        app.cb_budget_site.get.return_value = "신인천"
        app.budget_view_start.get_date.return_value = START
        app.budget_view_end.get_date.return_value = END
        budget = calculate(300, 100, 0, 0, 0)
        view.show_statement(app, lambda _: (budget, budget))
        window = next(w for w in root.winfo_children() if isinstance(w, tk.Toplevel))
        window.withdraw()
        def descendants(parent):
            for widget in parent.winfo_children():
                yield widget
                yield from descendants(widget)
        widgets = list(descendants(window))
        tree = next(w for w in widgets if isinstance(w, ttk.Treeview))
        def total():
            return tree.item(tree.get_children()[-1], "values")
        assert total()[-1] == "—"
        next(w for w in widgets if isinstance(w, ttk.Checkbutton)).invoke()
        assert total()[-2:] == ("117", "183")
    finally:
        root.destroy()


def test_budget_same_minute_and_export(data, tmp_path, monkeypatch):
    import tkinter as tk
    from tkinter import ttk
    from site_apps.central.src.views import budget_view as view
    try:
        root = tk.Tk()
    except tk.TclError as error:
        pytest.skip(str(error))
    root.withdraw()
    try:
        cols = ("Date", "검사단가", "출장비", "OT합계", "합계", "총기성액", "예상이윤")
        tree = ttk.Treeview(root, columns=cols)
        for col in cols:
            tree.heading(col, text=col)
        frame = data.iloc[:2].copy()
        frame["User"] = ["김", ""]
        frame["WorkTime"] = ["09:00~23:00", ""]
        frame["OT"] = [21000, 0]
        app = SimpleNamespace(site_profile=PROFILE, daily_usage_df=frame, budget_view_cols=cols,
                              budget_view_tree=tree, materials_df=pd.DataFrame(), cb_budget_view_site=Mock(),
                              budget_view_start=Mock(), budget_view_end=Mock())
        app.cb_budget_view_site.get.return_value = "신인천"
        app.budget_view_start.get_date.return_value = START
        app.budget_view_end.get_date.return_value = END
        view.update_budget_site_view_impl(app)
        assert len(tree.get_children()) == 3
        total = tree.item(tree.get_children()[-1], "values")
        assert total[1:] == ("200", "20", "21,000", "200", "200", "-20,820")
        dest = tmp_path / "sales.xlsx"
        monkeypatch.setattr(view.filedialog, "asksaveasfilename", lambda **kwargs: str(dest))
        monkeypatch.setattr(view, "messagebox", Mock())
        view.export_budget_sales_status_impl(app)
        exported = pd.read_excel(dest)
        assert len(exported) == 3 and int(exported["합계"].iloc[-1]) == 200
    finally:
        root.destroy()
