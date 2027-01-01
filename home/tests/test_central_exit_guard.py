from types import SimpleNamespace
from unittest.mock import Mock, patch

from site_apps.central.src.controllers import event_controller as events


def make_app():
    log = SimpleNamespace(_log_baseline={}, _capture_log_input=lambda: {})
    return SimpleNamespace(root=Mock(), tab_daily_work_log=log, save_tab_config=Mock(),
                           is_ready=True, _budget_baseline={}, _capture_budget_input=lambda: {})


def test_cancel_preserves_pending_cell_and_budget():
    app = make_app()
    log = app.tab_daily_work_log
    values = {}
    log._active_editor_state = {'row': 0}
    log._commit_active_cell_editor = lambda: values.update(rt=3)
    log._capture_log_input = lambda: values
    app._capture_budget_input = lambda: {'details': [12]}
    with patch.object(events.messagebox, 'askyesno', return_value=False) as ask:
        events.on_closing_impl(app)
    ask.assert_called_once()
    assert '작업/감독일보' in ask.call_args.args[1] and '실행예산서' in ask.call_args.args[1]
    assert ask.call_args.kwargs['default'] == 'no'
    assert values == {'rt': 3} and app.is_ready
    app.save_tab_config.assert_not_called()
    app.root.destroy.assert_not_called()


def test_unchanged_exits_without_question():
    app = make_app()
    with patch.object(events.messagebox, 'askyesno') as ask:
        events.on_closing_impl(app)
    ask.assert_not_called()
    app.root.destroy.assert_called_once()


def test_export_blocks_exit_before_discard():
    app = make_app()
    app._capture_budget_input = lambda: {'amount': 42}
    app.batch_export_active = True
    with patch.object(events.messagebox, 'showinfo'), patch.object(events.messagebox, 'askyesno', return_value=True) as ask:
        events.on_closing_impl(app)
        ask.assert_not_called()
        app.root.destroy.assert_not_called()
        app.batch_export_active = False
        events.on_closing_impl(app)
        ask.assert_called_once()
    app.root.destroy.assert_called_once()
