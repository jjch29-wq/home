from types import SimpleNamespace
from unittest.mock import Mock, patch

import pandas as pd
import pytest

from site_apps.central.src.services import inventory_backup as store
from site_apps.central.src.services.data_loader import save_data_impl
from site_apps.central.src.views import inventory_backup as ui


@pytest.fixture
def saved(tmp_path):
    path = tmp_path / 'Material_Inventory.xlsx'
    app = SimpleNamespace(db_path=str(path), materials_df=pd.DataFrame({'MaterialID': [1]}),
                          transactions_df=pd.DataFrame(columns=['MaterialID', 'Date']),
                          daily_usage_df=pd.DataFrame({'Usage': [1, 2]}),
                          budget_df=pd.DataFrame({'Site': ['A']}), monthly_usage_df=pd.DataFrame(),
                          settings_df=pd.DataFrame(), show_error_dialog=Mock())
    assert save_data_impl(app)
    raw = path.read_bytes()
    first, = store.versions(path)
    app.daily_usage_df = pd.DataFrame({'Usage': [3]})
    assert save_data_impl(app)
    assert len(store.versions(path)) == 2
    return app, path, first, raw


def test_complete_roundtrip_and_rescue(saved):
    _, path, backup, raw = saved
    live = path.read_bytes()
    selected, counts = store.preview(path, backup)
    assert counts['DailyUsage'] == 2 and counts['Budget'] == 1
    rescue = store.restore(path, backup, selected, live)
    assert rescue.read_bytes() == live and path.read_bytes() == raw
    assert pd.read_excel(path, sheet_name='DailyUsage')['Usage'].tolist() == [1, 2]
    assert rescue not in store.versions(path)
    store.restore(path, rescue, store.preview(path, rescue)[0], raw)
    assert path.read_bytes() == live


@pytest.mark.parametrize('original', [None, b'corrupt workbook'])
def test_missing_and_broken_files(saved, original):
    _, path, backup, raw = saved
    if original is None:
        path.unlink()
    else:
        path.write_bytes(original)
    rescue = store.restore(path, backup, raw, original)
    assert path.read_bytes() == raw
    assert (rescue is None if original is None else rescue.read_bytes() == original)


def test_tamper_wrong_file_and_changed_live_are_rejected(saved):
    _, path, backup, raw = saved
    before = path.read_bytes()
    with pytest.raises(ValueError):
        store.preview(path.with_name('other.xlsx'), backup)
    path.write_bytes(b'changed')
    with pytest.raises(ValueError):
        store.restore(path, backup, raw, before)
    backup.write_bytes(before)
    with pytest.raises(ValueError):
        store.preview(path, backup)
    with pytest.raises(ValueError):
        store.restore(path, backup, raw, b'changed')
    assert path.read_bytes() == b'changed'


def test_retention_keeps_manual_and_unrelated_files(saved):
    _, path, _, _ = saved
    extra = store.directory(path) / 'before_restore_old.xlsx'
    extra.write_bytes(b'keep')
    for i in range(32):
        store.snapshot(path, str(i).encode())
    assert len(store.versions(path)) == 30
    assert extra.read_bytes() == b'keep'
    assert store.versions(path)[0].read_bytes() == b'31'


def test_failed_previous_backup_aborts_but_failure_after_commit_does_not_retry(saved):
    app, path, _, _ = saved
    live = path.read_bytes()
    app.daily_usage_df = pd.DataFrame({'Usage': [4]})
    with patch.object(store, 'snapshot', side_effect=PermissionError):
        assert not save_data_impl(app)
    assert path.read_bytes() == live
    with patch.object(store, 'snapshot', side_effect=[None, PermissionError]):
        assert save_data_impl(app)
    assert app._inventory_backup_failed
    assert pd.read_excel(path, sheet_name='DailyUsage').at[0, 'Usage'] == 4


def test_startup_requires_confirmation_and_consumes_request_once(saved, tmp_path):
    _, path, backup, raw = saved
    live = path.read_bytes()
    marker = tmp_path / 'request.txt'
    with patch.object(ui, 'request_file', return_value=marker), patch.object(ui, 'messagebox') as dialogs:
        marker.write_text(backup.name, encoding='utf-8')
        dialogs.askyesno.return_value = False
        assert not ui.startup_restore(None, path)
        assert path.read_bytes() == live and not marker.exists()
        marker.write_text(backup.name, encoding='utf-8')
        dialogs.askyesno.return_value = True
        assert ui.startup_restore(None, path)
        assert path.read_bytes() == raw and not marker.exists()
        assert not ui.startup_restore(None, path)
