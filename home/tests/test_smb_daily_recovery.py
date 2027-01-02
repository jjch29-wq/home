import json
from types import SimpleNamespace
from unittest.mock import Mock, patch

import pytest

from site_apps.central.src.views import smb_daily_recovery as recovery
from site_apps.central.src.controllers.event_controller import on_closing_impl


def editor(tmp_path):
    fields = dict(date='2027-01-01', site='', ndt_vars={}, ndt_costs={},
                  inspection_batch=[], amount='', main_memo='')
    app = SimpleNamespace(site_profile=SimpleNamespace(profile_id="smb_general", site_type="smb_general"),
                          root=Mock(), inspection_batch=Mock(editing=None), cb_daily_client=Mock(),
                          daily_draft_status=Mock(), notebook=Mock(), tab_daily_usage=Mock(),
                          ent_daily_date=Mock(), update_recent_entries_view=Mock())
    app.cb_daily_client.get.return_value = 'client'
    app.inspection_batch.snapshot.side_effect = lambda **kwargs: fields.copy()
    app.inspection_batch.serialize.side_effect = lambda: fields["inspection_batch"]
    draft = recovery.DailyRecovery(app, tmp_path / 'draft.json')
    return fields, draft


def test_sinincheon_draft_isolated(tmp_path, monkeypatch):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    data, first = editor(tmp_path)
    smb = recovery.recovery_path(first.app)
    profile = SimpleNamespace(profile_id="sinincheon", site_type="annual_contract")
    first.app.site_profile = profile
    recovery.start_recovery(first.app)
    draft = first.app.daily_recovery
    try:
        data.update(site="1CC", main_memo="MT")
        assert draft.flush() and draft.path.exists() and not smb.exists()
    finally:
        draft.stop()
    _, second = editor(tmp_path)
    second.app.site_profile = profile
    with patch.object(recovery.messagebox, "askyesno", return_value=True):
        recovery.start_recovery(second.app)
    try:
        assert second.app.inspection_batch.restore_editor.call_args.args[0]["site"] == "1CC"
    finally:
        second.app.daily_recovery.stop()


def test_checkpoint_and_recovery_after_restart(tmp_path):
    data, first = editor(tmp_path)
    first.start()
    try:
        first.tick()
        assert not first.path.exists()
        data.update(site='A', amount='1.6802', main_memo='memo', inspection_batch=[{'common_data': {}, 'records_to_save': [{'job': 1}]}])
        first.app.inspection_batch.editing = 0
        first.tick()
        with patch.object(recovery, 'write_draft') as write:
            assert first.flush()
            write.assert_not_called()
    finally:
        first.stop()
    _, second = editor(tmp_path)
    try:
        with patch.object(recovery.messagebox, 'askyesno', return_value=True):
            second.start()
        values, index = second.app.inspection_batch.restore_editor.call_args.args
        assert index == 0 and values['amount'] == '1.6802'
        assert values['main_memo'] == 'memo' and values['inspection_batch'] == [{'common_data': {}, 'records_to_save': [{'job': 1}]}]
        second.reset()
        second.tick()
        assert not second.path.exists()
    finally:
        second.stop()


def test_failed_replace_keeps_previous_draft_and_retries(tmp_path):
    data, draft = editor(tmp_path)
    draft.start()
    try:
        data['amount'] = '1'
        assert draft.flush()
        original = draft.path.read_bytes()
        data['amount'] = '2'
        with patch.object(recovery.Path, 'replace', side_effect=PermissionError):
            assert not draft.flush()
        assert draft.path.read_bytes() == original
        assert draft.flush()
        assert json.loads(draft.path.read_text(encoding='utf-8'))['editor']['amount'] == '2'
        data['amount'] = ''
        assert draft.flush() and not draft.path.exists()
    finally:
        draft.stop()


def test_corrupt_draft_is_not_overwritten(tmp_path):
    _, draft = editor(tmp_path)
    draft.path.write_bytes(b'{')
    try:
        with pytest.raises(ValueError):
            draft.start()
        assert not draft.flush()
        assert draft.path.read_bytes() == b'{'
    finally:
        draft.stop()


def test_decline_removes_draft(tmp_path):
    data, first = editor(tmp_path)
    first.start()
    try:
        data['site'] = 'Site'
        assert first.flush()
    finally:
        first.stop()
    _, second = editor(tmp_path)
    try:
        with patch.object(recovery.messagebox, 'askyesno', return_value=False):
            second.start()
        second.app.inspection_batch.restore_editor.assert_not_called()
        assert not second.path.exists()
    finally:
        second.stop()


def test_close_can_be_cancelled_if_final_checkpoint_fails(tmp_path):
    data, draft = editor(tmp_path)
    draft.app.daily_recovery = draft
    draft.start()
    try:
        data['amount'] = '4'
        with patch.object(recovery, 'write_draft', side_effect=OSError), \
                patch.object(recovery.messagebox, 'askyesno', return_value=False):
            on_closing_impl(draft.app)
        draft.app.root.destroy.assert_not_called()
        assert draft.ready and draft.flush()
    finally:
        draft.stop()


def test_other_profile_cannot_restore(tmp_path):
    fields, first = editor(tmp_path)
    first.start()
    try:
        fields["site"] = "Site"
        assert first.flush()
    finally:
        first.stop()
    _, second = editor(tmp_path)
    second.app.site_profile.profile_id = "another"
    try:
        with pytest.raises(ValueError):
            second.start()
        assert second.path.exists()
        second.app.inspection_batch.restore_editor.assert_not_called()
    finally:
        second.stop()
    second.app.site_profile.site_type = "annual_unit"
    recovery.start_recovery(second.app)
    assert not hasattr(second.app, "daily_recovery")


@pytest.mark.skipif(recovery.os.name != "nt", reason="Windows file lock")
def test_second_window_cannot_replace_draft(tmp_path):
    _, first = editor(tmp_path)
    _, second = editor(tmp_path)
    first.start()
    try:
        with pytest.raises(OSError):
            second.start()
        assert not second.flush()
    finally:
        second.stop()
        first.stop()
