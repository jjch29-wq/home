import sys
from datetime import date
import tkinter as tk
from pathlib import Path
from tkinter import ttk
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.views import sinincheon_shortcuts as ui
from site_apps.central.src.views import sinincheon_daily_input as daily


class ShortcutTests(unittest.TestCase):
    def test_move_date_cancel_and_accept(self):
        entry = Mock()
        entry.get_date.return_value = date(2026, 12, 31)
        entry.set_date.side_effect = lambda value: setattr(entry.get_date, 'return_value', value)
        app = SimpleNamespace(ent_daily_date=entry, root=None, inspection_batch=Mock(),
                              cb_daily_company=Mock(), cb_daily_site=Mock(),
                              clear_daily_usage_form_all=Mock(), update_recent_entries_view=Mock(),
                              _get_usage_session_data=lambda: {'inspection_batch': ['draft']})
        with patch('site_apps.central.src.views.daily_date_context.messagebox.askyesno',
                   side_effect=[False, True, True, True]):
            daily.move_date(app, 1)
            self.assertEqual(entry.get_date(), date(2026, 12, 31))
            app.inspection_batch.clear.assert_not_called()
            app.clear_daily_usage_form_all.assert_not_called()
            daily.move_date(app, 1)
            self.assertEqual(app._daily_recent_date_filter, date(2027, 1, 1))
            app.update_recent_entries_view.assert_called_once()
            daily.move_date(app, -1)
            self.assertEqual(entry.get_date(), date(2026, 12, 31))
            daily.move_date(app, 0)
            self.assertEqual(entry.get_date(), date.today())

    def test_daily_check_and_staging(self):
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        root.withdraw()
        self.addCleanup(root.destroy)
        bar = ttk.Frame(root)
        app = SimpleNamespace(daily_input_actions=bar, btn_daily_add=ttk.Button(bar),
                              entry_canvas=tk.Canvas(root), inspection_batch=Mock(), save_data=Mock())
        for (name, _), value in zip(daily.FIELDS, ('1CC', 'MT', '배관', '0', '개', '0')):
            field = ttk.Entry(root)
            field.insert(0, value)
            setattr(app, name, field)
        daily.install(app)
        self.assertTrue(app.ent_daily_test_amount.bind('<F8>'))
        app.btn_daily_add.invoke()
        self.assertIn('검사량', app._daily_check_hint.cget('text'))
        self.assertTrue(app.ent_daily_test_amount.selection_present())
        app.inspection_batch.add.assert_not_called()
        app.ent_daily_test_amount.delete(0, 'end')
        app.ent_daily_test_amount.insert(0, '1,200')
        app.btn_daily_add.invoke()
        app.inspection_batch.add.assert_called_once()
        app.save_data.assert_not_called()

    def test_first_missing_field(self):
        app = SimpleNamespace()
        for name, _ in daily.FIELDS:
            setattr(app, name, Mock())
            getattr(app, name).get.return_value = ' '
        for name, label in daily.FIELDS:
            field, message = daily.first_issue(app)
            self.assertIs(field, getattr(app, name))
            self.assertIn(label, message)
            field.get.return_value = '1'
        for value in ['-1', 'nan', 'inf', '단가']:
            app.ent_daily_unit_price.get.return_value = value
            self.assertIs(daily.first_issue(app)[0], app.ent_daily_unit_price)

    def test_saved_status_never_masks_failure(self):
        app = SimpleNamespace(_save_summary=Mock(), _inventory_load_failed=True)
        for state, word in ((True, '차단'), (False, '마지막 저장')):
            app._inventory_load_failed = state
            ui.update_status(app, '기록 없음', '완료 15:00')
            self.assertIn(word, app._save_summary.configure.call_args.kwargs['text'])
        app._inventory_backup_failed = True
        ui.update_status(app, '기록 없음', '완료 15:00')
        self.assertIn('백업 실패', app._save_summary.configure.call_args.kwargs['text'])
        ui.update_status(app, '기록 없음', '실패')
        self.assertIn('저장 실패', app._save_summary.configure.call_args.kwargs['text'])

    @patch.object(ui, 'messagebox')
    def test_input_check_is_read_only(self, box):
        app = SimpleNamespace(root=None, materials_df=pd.DataFrame({'MaterialID': [1]}),
            transactions_df=pd.DataFrame(columns=['Date', 'MaterialID', 'Type', 'Quantity']),
            daily_usage_df=pd.DataFrame([dict(Date='2026-01-01', Site='')]))
        before = app.daily_usage_df.copy()
        ui.check_input(app)
        self.assertIn('현장 누락', box.showwarning.call_args.args[1])
        pd.testing.assert_frame_equal(app.daily_usage_df, before)
        app.daily_usage_df.loc[0, 'Site'] = '1CC'
        ui.check_input(app)
        box.showinfo.assert_called_once()

    def test_search_and_navigation(self):
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        root.withdraw()
        self.addCleanup(root.destroy)
        book = ttk.Notebook(root)
        book.pack()
        for name in ('현재 재고 현황', '현장별 일일 사용량 기입', '작업/감독일보', '기성 정산 (NDT)'):
            book.add(ttk.Frame(book), text=name)
        book.hide(0)
        book.tab(3, state='disabled')
        self.assertFalse(ui.matches(book, '재고'))
        self.assertFalse(ui.matches(book, '청구'))
        self.assertEqual(len(ui.matches(book, '일일 입력')), 1)
        app = SimpleNamespace(root=root, notebook=book)
        banner, status = ttk.Frame(root), ttk.Frame(root)
        ui.add_shortcuts(app, banner, status, Mock())
        self.assertTrue(root.bind('<Control-k>'))
        banner.winfo_children()[0].invoke()
        dialog = app._screen_search
        dialog.withdraw()
        frame = dialog.winfo_children()[0]
        entry = next(w for w in frame.winfo_children() if isinstance(w, ttk.Entry))
        go = next(w for w in frame.winfo_children() if isinstance(w, ttk.Frame)).winfo_children()[-1]
        entry.insert(0, '없는 화면')
        self.assertTrue(go.instate(['disabled']))
        entry.delete(0, 'end')
        entry.insert(0, '작업일보')
        go.invoke()
        self.assertEqual(book.index('current'), 2)
        self.assertFalse(dialog.winfo_exists())


if __name__ == '__main__':
    unittest.main()
