import sys
import tkinter as tk
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.controllers.event_controller import on_closing_impl
from site_apps.central.src.services import sinincheon_refresh as sync
from site_apps.central.src.services.data_loader import load_data_impl, save_data_impl
from site_apps.central.src.views import sinincheon_changes as changes_ui


def _make_sinincheon_app(tmp_dir: Path):
    inv_path = tmp_dir / 'Material_Inventory.xlsx'
    ops_dir = tmp_dir / 'profiles' / 'sinincheon' / 'data'
    ops_dir.mkdir(parents=True, exist_ok=True)
    ops_path = ops_dir / 'Operations_Data.xlsx'

    materials = pd.DataFrame({'MaterialID': [1], '품목명': ['세척제'], '수량': [10.0], 'Active': [1]})
    transactions = pd.DataFrame(columns=['Date', 'MaterialID', 'Site', 'Type', 'Quantity', 'Note', 'User'])
    monthly = pd.DataFrame(columns=['MaterialID', 'Year', 'Month', 'Site', 'Usage', 'Note', 'EntryDate'])
    daily = pd.DataFrame([{
        'Date': '2026-12-28',
        'Site': '1CC',
        'MaterialID': 1,
        'Usage': 2.0,
        'Note': '초기 메모',
        'EntryTime': '2026-12-28 09:00:00',
        '검사량': 2.0,
        '단가': 1000.0,
        '출장비': 0.0,
        '일식': 0.0,
        '검사비': 2000.0,
    }])
    budget = pd.DataFrame(columns=['Site', 'Revenue'])
    settings = pd.DataFrame(columns=['Category', 'Name', 'Spec', 'Unit', 'Rate'])

    with pd.ExcelWriter(inv_path, engine='openpyxl') as writer:
        materials.to_excel(writer, sheet_name='Materials', index=False)
        transactions.to_excel(writer, sheet_name='Transactions', index=False)
    with pd.ExcelWriter(ops_path, engine='openpyxl') as writer:
        monthly.to_excel(writer, sheet_name='MonthlyUsage', index=False)
        daily.to_excel(writer, sheet_name='DailyUsage', index=False)
        budget.to_excel(writer, sheet_name='Budget', index=False)
        settings.to_excel(writer, sheet_name='Settings', index=False)

    profile = SimpleNamespace(profile_id='sinincheon', is_central=False, inventory_mode='shared')
    app = SimpleNamespace(
        db_path=str(inv_path),
        bundle_dir=str(tmp_dir),
        config_path=str(tmp_dir / 'config.json'),
        site_profile=profile,
        is_ready=True,
        show_error_dialog=Mock(),
        refresh_inquiry_filters=Mock(),
        refresh_operating_data_status=Mock(),
        extract_sn_from_model=lambda m, s: (m, s),
        _sync_dataframe_schema=lambda df, name: df,
        _history_tab_cache={},
    )
    app.load_data = lambda: load_data_impl(app)
    app.save_data = lambda: save_data_impl(app)
    with patch('site_apps.central.src.site_profile.get_power_report_data_dir', return_value=ops_dir):
        load_data_impl(app)
    return app, inv_path, ops_path


class SinincheonRefreshTests(unittest.TestCase):
    def setUp(self):
        import tempfile
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self._tmp.name)
        self.addCleanup(self._tmp.cleanup)

    def _patch_ops(self, ops_path: Path):
        return patch('site_apps.central.src.site_profile.get_power_report_data_dir', return_value=ops_path.parent)

    def test_external_change_auto_reloads_when_no_local_edits(self):
        app, _, ops_path = _make_sinincheon_app(self.tmp_dir)
        with self._patch_ops(ops_path):
            self.assertTrue(sync.enabled(app))
            self.assertFalse(sync.has_edits(app))
            self.assertEqual(sync.external_changes(app), [])

            # Simulate another PC modifying Operations_Data.xlsx
            with pd.ExcelWriter(ops_path, engine='openpyxl') as writer:
                ext_daily = app.daily_usage_df.copy()
                ext_daily.loc[0, 'Note'] = '외부 수정 반영'
                ext_daily.to_excel(writer, sheet_name='DailyUsage', index=False)
                app.monthly_usage_df.to_excel(writer, sheet_name='MonthlyUsage', index=False)
                app.budget_df.to_excel(writer, sheet_name='Budget', index=False)
                app.settings_df.to_excel(writer, sheet_name='Settings', index=False)

            self.assertEqual(sync.external_changes(app), ['신인천 업무'])
            self.assertTrue(sync.refresh_external(app))
            self.assertEqual(app.daily_usage_df.loc[0, 'Note'], '외부 수정 반영')
            self.assertEqual(sync.external_changes(app), [])

    def test_external_change_preserves_unsaved_edits_and_sets_notice(self):
        app, _, ops_path = _make_sinincheon_app(self.tmp_dir)
        with self._patch_ops(ops_path):
            app.daily_usage_df.loc[0, 'Note'] = '내 미저장 수정'
            self.assertTrue(sync.has_edits(app))

            with pd.ExcelWriter(ops_path, engine='openpyxl') as writer:
                ext_daily = app._loaded_tables['daily_usage_df'].copy()
                ext_daily.loc[0, 'Note'] = '외부 PC 수정'
                ext_daily.to_excel(writer, sheet_name='DailyUsage', index=False)
                app.monthly_usage_df.to_excel(writer, sheet_name='MonthlyUsage', index=False)
                app.budget_df.to_excel(writer, sheet_name='Budget', index=False)
                app.settings_df.to_excel(writer, sheet_name='Settings', index=False)

            self.assertFalse(sync.refresh_external(app))
            self.assertEqual(app.daily_usage_df.loc[0, 'Note'], '내 미저장 수정')
            self.assertIn('미저장 자료 보호 중', app._refresh_notice)
            app.refresh_operating_data_status.assert_called()

    def test_reload_checked_restores_previous_state_on_corrupt_file(self):
        app, _, ops_path = _make_sinincheon_app(self.tmp_dir)
        with self._patch_ops(ops_path):
            app.daily_usage_df.loc[0, 'Note'] = '보호될 로컬 값'
            ops_path.write_bytes(b'not a valid xlsx file')
            with self.assertRaises(RuntimeError):
                sync.reload_checked(app)
            self.assertEqual(app.daily_usage_df.loc[0, 'Note'], '보호될 로컬 값')
            self.assertTrue(app._inventory_load_failed)
            self.assertIn('기존 자료 유지', app._refresh_notice)

    def test_focus_watch_throttles_and_auto_reloads_when_clean(self):
        app, _, ops_path = _make_sinincheon_app(self.tmp_dir)
        app.daily_usage_tree = Mock()
        app.update_daily_usage_view = Mock()
        with self._patch_ops(ops_path):
            # First check at t=10.0 finds no change
            self.assertFalse(sync.check_external_on_focus(app, min_interval=3.0, now=10.0))

            # Modify file externally
            with pd.ExcelWriter(ops_path, engine='openpyxl') as writer:
                ext_daily = app.daily_usage_df.copy()
                ext_daily.loc[0, 'Note'] = '포커스 자동 갱신'
                ext_daily.to_excel(writer, sheet_name='DailyUsage', index=False)
                app.monthly_usage_df.to_excel(writer, sheet_name='MonthlyUsage', index=False)
                app.budget_df.to_excel(writer, sheet_name='Budget', index=False)
                app.settings_df.to_excel(writer, sheet_name='Settings', index=False)

            # Within 3s throttle window -> skipped
            self.assertFalse(sync.check_external_on_focus(app, min_interval=3.0, now=11.5))
            self.assertEqual(app.daily_usage_df.loc[0, 'Note'], '초기 메모')

            # After 3s throttle window -> reloads and refreshes views
            self.assertTrue(sync.check_external_on_focus(app, min_interval=3.0, now=14.0))
            self.assertEqual(app.daily_usage_df.loc[0, 'Note'], '포커스 자동 갱신')
            app.update_daily_usage_view.assert_called_once()

    def test_confirm_close_blocks_on_cancel_or_failed_save_and_protects_pending_batch(self):
        app, _, ops_path = _make_sinincheon_app(self.tmp_dir)
        app.root = Mock()
        app.save_tab_config = Mock()
        with self._patch_ops(ops_path):
            app.daily_usage_df.loc[0, 'Note'] = '미저장 변경'

            # 1) Cancel -> blocks close
            with patch('tkinter.messagebox.askyesnocancel', return_value=None):
                self.assertFalse(sync.confirm_close(app))
                on_closing_impl(app)
                app.root.destroy.assert_not_called()

            # 2) Yes, but save fails -> blocks close
            app.save_data = Mock(return_value=False)
            with patch('tkinter.messagebox.askyesnocancel', return_value=True):
                self.assertFalse(sync.confirm_close(app))
                app.save_data.assert_called_once()

            # 3) Yes and save succeeds -> allows close
            app.save_data = Mock(return_value=True)
            with patch('tkinter.messagebox.askyesnocancel', return_value=True):
                self.assertTrue(sync.confirm_close(app))

            # 4) Clean tables, but pending inspection_batch plans -> asks askyesno
            sync.remember(app)
            app.inspection_batch = SimpleNamespace(plans=[{'site': '1CC'}])
            with patch('tkinter.messagebox.askyesno', side_effect=[False, True]):
                self.assertFalse(sync.confirm_close(app))
                self.assertTrue(sync.confirm_close(app))

    def test_compare_rows_and_backup_edits_literal_formulas(self):
        app, inv_path, ops_path = _make_sinincheon_app(self.tmp_dir)
        with self._patch_ops(ops_path):
            inv_before = inv_path.read_bytes()
            ops_before = ops_path.read_bytes()

            # Edit cell with formula-like text and add a row
            app.daily_usage_df.loc[0, 'Note'] = '=SUM(A1:A2)'
            extra = app.daily_usage_df.iloc[[0]].copy()
            extra.index = [99]
            extra.loc[99, 'Site'] = '2CC'
            app.daily_usage_df = pd.concat([app.daily_usage_df, extra])

            rows = sync.compare_rows(app, limit=50)
            self.assertTrue(any(r[0] == '일일기록' and r[1] == '추가' and r[2] == '1행' for r in rows))
            self.assertTrue(any(r[0] == '일일기록' and r[2] == 'Note' and r[4] == '=SUM(A1:A2)' for r in rows))

            review_file = sync.backup_edits(app)
            self.assertTrue(review_file.is_file())
            self.assertEqual(inv_path.read_bytes(), inv_before)
            self.assertEqual(ops_path.read_bytes(), ops_before)

            wb = openpyxl.load_workbook(review_file)
            ws = wb['DailyUsage']
            headers = [cell.value for cell in ws[1]]
            note_cell = ws.cell(row=2, column=headers.index('Note') + 1)
            self.assertEqual(note_cell.value, '=SUM(A1:A2)')
            self.assertEqual(note_cell.data_type, 's')
            wb.close()

    def test_open_changes_dialog_preserve_and_reload(self):
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        root.withdraw()
        self.addCleanup(root.destroy)

        app, _, ops_path = _make_sinincheon_app(self.tmp_dir)
        app.root = root
        app.daily_usage_tree = Mock()
        app.stock_tree = Mock()
        app.update_daily_usage_view = Mock()
        app.update_stock_view = Mock()
        with self._patch_ops(ops_path):
            app.daily_usage_df.loc[0, 'Note'] = '로컬 수정본'
            with pd.ExcelWriter(ops_path, engine='openpyxl') as writer:
                ext_daily = app._loaded_tables['daily_usage_df'].copy()
                ext_daily.loc[0, 'Note'] = '최신 디스크본'
                ext_daily.to_excel(writer, sheet_name='DailyUsage', index=False)
                app.monthly_usage_df.to_excel(writer, sheet_name='MonthlyUsage', index=False)
                app.budget_df.to_excel(writer, sheet_name='Budget', index=False)
                app.settings_df.to_excel(writer, sheet_name='Settings', index=False)

            dialog = changes_ui.open_changes(app)
            self.addCleanup(lambda: dialog.winfo_exists() and dialog.destroy())
            dialog.withdraw()
            body = dialog.winfo_children()[0]
            tree = next(w for w in body.winfo_children() if isinstance(w, tk.ttk.Treeview))
            self.assertGreaterEqual(len(tree.get_children()), 1)

            bar = next(w for w in body.winfo_children() if isinstance(w, tk.ttk.Frame))
            buttons = {b.cget('text'): b for b in bar.winfo_children() if isinstance(b, tk.ttk.Button)}
            with patch.object(changes_ui.messagebox, 'showinfo') as info_box, \
                 patch.object(changes_ui.messagebox, 'askyesno', return_value=True):
                buttons['사본 보관 후 다시 불러오기'].invoke()
                info_box.assert_called_once()
            self.assertEqual(app.daily_usage_df.loc[0, 'Note'], '최신 디스크본')
            app.update_daily_usage_view.assert_called_once()
            app.update_stock_view.assert_called_once()


if __name__ == '__main__':
    unittest.main()
