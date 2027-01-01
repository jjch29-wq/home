import json
from types import SimpleNamespace
from unittest.mock import Mock, patch

import pytest

from site_apps.central.src.views import daily_recovery as recovery
from site_apps.central.src.controllers.event_controller import on_closing_impl


def editor(tmp_path):
    fields = dict(date='2027-01-01', site='', ndt_vars={}, ndt_costs={},
                  inspection_batch=[], amount='', main_memo='')
    app = SimpleNamespace(root=Mock(), inspection_batch=Mock(editing=None), cb_daily_client=Mock(),
                          daily_draft_status=Mock(), notebook=Mock(), tab_daily_usage=Mock(),
                          ent_daily_date=Mock(), update_recent_entries_view=Mock())
    app.cb_daily_client.get.return_value = 'client'
    app.inspection_batch.snapshot.side_effect = lambda **kwargs: fields.copy()
    draft = recovery.DailyRecovery(app, tmp_path / 'draft.json')
    return fields, draft


def test_checkpoint_and_recovery_after_restart(tmp_path):
    data, first = editor(tmp_path)
    first.start()
    try:
        first.tick()
        assert not first.path.exists()
        data.update(site='A', amount='1.6802', main_memo='memo', inspection_batch=[{'job': 1}])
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
        assert values['main_memo'] == 'memo' and values['inspection_batch'] == [{'job': 1}]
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
