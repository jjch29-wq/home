from datetime import date
from types import SimpleNamespace
from unittest.mock import Mock, patch

import pytest

from site_apps.central.src.views import form_recovery as forms


def make_app(tmp_path):
    session = SimpleNamespace(path=tmp_path / 'daily-draft.json', ready=True, forms=[])
    app = SimpleNamespace(root=Mock(), daily_recovery=session, budget_draft_status=Mock(),
                          _budget_loaded_site='A', _budget_baseline={'fields': {'cost': '10'}, 'details': {}},
                          _budget_query=('A', date(2026, 1, 1), date(2026, 12, 31)),
                          cb_budget_view_site={'values': ('전체', 'A')})
    app._capture_budget_input = Mock(return_value={'fields': {'cost': '20'}, 'details': {}})
    return app


def make_log():
    return SimpleNamespace(_loaded_log_date='2026-12-30', _saved_log_fields={},
                           _log_baseline={'remarks': ''}, draft_status=Mock(),
                           _capture_log_input=Mock(return_value={'remarks': 'memo'}),
                           ndt_grid_entries=[{'구간정보': SimpleNamespace(_rt_retake_meta={'원본JointNo': 'J1'})}])


def test_drafts_are_independent_and_save_removes_only_committed_form(tmp_path):
    app, tab = make_app(tmp_path), make_log()
    forms.attach_draft(app)
    forms.attach_draft(app, tab)
    assert app.form_draft.flush() and tab.form_draft.flush()
    assert app.form_draft.path != tab.form_draft.path
    assert tab.form_draft.last['metadata'][0]['원본JointNo'] == 'J1'
    app._budget_baseline = app._capture_budget_input()
    assert app.form_draft.flush()
    assert not app.form_draft.path.exists() and tab.form_draft.path.exists()
    tab._log_baseline = tab._capture_log_input()
    assert tab.form_draft.flush() and not tab.form_draft.path.exists()


def test_missing_site_does_not_touch_another_budget(tmp_path):
    app = make_app(tmp_path)
    forms.attach_draft(app)
    assert app.form_draft.flush()
    other = make_app(tmp_path)
    other._budget_loaded_site = '전체'
    other.cb_budget_view_site['values'] = ('전체', 'B')
    with patch.object(forms.messagebox, 'askyesno', return_value=True), \
            patch.object(forms.messagebox, 'showwarning'), patch.object(forms, 'restore_budget') as restore:
        forms.attach_draft(other)
        restore.assert_not_called()
    assert not other.form_draft.ready and other.form_draft.path.exists()


def test_date_load_failure_preserves_draft(tmp_path):
    app, tab = make_app(tmp_path), make_log()
    forms.attach_draft(app, tab)
    assert tab.form_draft.flush()
    fresh = make_log()
    fresh._capture_log_input.return_value = fresh._log_baseline
    fresh._loaded_log_date = '2027-01-01'
    fresh.date_entry = Mock()
    fresh.on_date_change = Mock()
    draft = forms.FormDraft(app, fresh)
    with patch.object(forms.messagebox, 'askyesno', return_value=True), pytest.raises(ValueError):
        draft.recover()
    fresh.date_entry.set_date.assert_called_once_with(date(2026, 12, 30))
    assert draft.path.exists()


def test_declining_changed_original_preserves_both_versions(tmp_path):
    app, tab = make_app(tmp_path), make_log()
    forms.attach_draft(app, tab)
    assert tab.form_draft.flush()
    tab._log_baseline = {'remarks': 'changed'}
    tab._capture_log_input.return_value = tab._log_baseline
    draft = forms.FormDraft(app, tab)
    with patch.object(forms.messagebox, 'askyesno', side_effect=[True, False]), \
            patch.object(forms, 'restore_log') as restore, pytest.raises(ValueError):
        draft.recover()
    restore.assert_not_called()
    assert draft.path.exists()
