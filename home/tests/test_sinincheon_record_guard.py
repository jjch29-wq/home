from types import SimpleNamespace
from unittest.mock import Mock, patch

import pandas as pd
import pytest

from site_apps.central.src import site_profile
from site_apps.central.src.power_inspection_log import save_rows, read_rows
from site_apps.central.src.services import power_record_guard as guard
from site_apps.central.src.services.power_billing_claims import append_claim


@pytest.fixture
def case(tmp_path, monkeypatch):
    profile = site_profile.load_site_profile("sinincheon")
    monkeypatch.setenv("PMI_SININCHEON_REPORT_DATA_DIR", str(tmp_path))
    monkeypatch.setattr(guard, "get_profile_data_dir", lambda p: str(tmp_path))
    monkeypatch.setattr(guard, "load_closures", lambda p: {"2CC": {"inspection_date": "2026-06-21"}})
    path = tmp_path / "power_inspection_2026-06-21.json"
    rows = [dict(id="a", scope="1CC", quantity="3"), dict(id="b", scope="2CC", quantity="1")]
    save_rows(path, rows)
    daily = pd.DataFrame({"Date": ["2026-06-21"] * 2,
                          "ClientRequestID": ["manual", "power-inspection:sinincheon:a"]}, index=[5, 8])
    return SimpleNamespace(profile=profile, path=path, rows=rows, daily=daily,
                           claim=tmp_path / "power_claims_test.json")


def test_billed_inspection_and_mixed_daily_delete(case):
    c = case
    save_rows(c.claim, [{"round_no": 1, "sources": [{"id": "a"}]}])
    for updated in (c.rows[1:], [dict(c.rows[0], quantity="5"), c.rows[1]]):
        with pytest.raises(ValueError, match="기성 청구"):
            guard.save_inspections(c.profile, c.path, c.rows, updated)
    with pytest.raises(ValueError, match="기성 청구"):
        guard.check_daily_delete(c.profile, c.daily)
    assert read_rows(c.path) == c.rows
    assert not guard.check_daily_delete(c.profile, c.daily.loc[[5]])
    evidence = [dict(c.rows[0], photos=[], evidence="MT-1"), c.rows[1]]
    guard.save_inspections(c.profile, c.path, c.rows, evidence)
    assert read_rows(c.path) == evidence


def test_closed_and_open(case):
    c = case
    with pytest.raises(ValueError, match="준공"):
        guard.save_inspections(c.profile, c.path, c.rows, c.rows[:1])
    assert guard.check_daily_delete(c.profile, c.daily)
    guard.save_inspections(c.profile, c.path, c.rows, c.rows[1:])
    with pytest.raises(ValueError, match="원본"):
        guard.check_daily_delete(c.profile, c.daily)
    with pytest.raises(ValueError, match="다른 창"):
        guard.save_inspections(c.profile, c.path, c.rows, [])


def test_daily_delete_excludes_claim_save(case):
    with guard.locked_daily_delete(case.profile, case.daily):
        with pytest.raises(ValueError, match="다른 창"):
            append_claim(case.claim, [], dict(round_no=1, sources=[dict(id="a")]))
    assert not case.claim.exists()
    assert not case.path.with_name("power_claims.lock").exists()


def test_claim_changed_while_confirming(case):
    claim = dict(round_no=1, sources=[dict(id="a")])
    with pytest.raises(ValueError, match="근거"):
        append_claim(case.claim, [], claim, recheck=lambda: None)
    assert not case.claim.exists()
    append_claim(case.claim, [], claim, recheck=lambda: claim)
    assert read_rows(case.claim) == [claim]


def test_bulk_dates_no_partial_changes(case):
    from site_apps.central.src.views import app_dialogs
    app = SimpleNamespace(site_profile=case.profile, daily_usage_tree=Mock(), daily_usage_df=case.daily,
                          root=Mock(), save_data=Mock())
    app.daily_usage_tree.selection.return_value = ["5", "8"]
    app.daily_usage_tree.item.side_effect = lambda item, key: [item]
    with patch.object(app_dialogs.simpledialog, "askstring", return_value="2026-06-22"), \
            patch.object(app_dialogs, "messagebox") as messages:
        app_dialogs.AppDialogsMixin.open_bulk_daily_usage_date_dialog(app)
    assert "검사일보" in messages.showwarning.call_args.args[1]
    app.save_data.assert_not_called()
    assert case.daily.Date.tolist() == ["2026-06-21"] * 2
