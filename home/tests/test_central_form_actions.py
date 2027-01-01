from pathlib import Path
import sys
from tkinter import ttk
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.views.form_actions import bind_save, confirm_reset
from site_apps.central.src.views.inout_view import InoutViewMixin


class FormActionsTests(unittest.TestCase):
    def test_shortcut_respects_focus_and_destroyed_form(self):
        root = create_root()
        self.addCleanup(root.destroy)
        root.geometry('300x120')
        fields = []
        calls = []
        for name in ('first', 'second'):
            form = ttk.Frame(root)
            form.pack()
            entry = ttk.Entry(form)
            entry.pack()
            fields.append(entry)
            bind_save(form, lambda key=name: calls.append(key))
        root.update()
        for field in fields:
            field.focus_force()
            root.update()
            field.event_generate('<Control-s>')
        self.assertEqual(calls, ['first', 'second'])
        fields[0].master.destroy()
        fields[1].event_generate('<Control-s>')
        self.assertEqual(calls, ['first', 'second', 'second'])

    def test_reset_requires_confirmation(self):
        reset = Mock()
        with patch('tkinter.messagebox.askyesno', side_effect=[False, True]):
            confirm_reset(None, '초기화', '확인', reset)
            reset.assert_not_called()
            confirm_reset(None, '초기화', '확인', reset)
            reset.assert_called_once_with()

    def setUp(self):
        def field(value):
            widget = Mock()
            widget.get.return_value = value
            return widget
        item = {'MaterialID': 7, '품목명': '시험재', '창고': 'A'}
        self.app = SimpleNamespace(
            root=None, cb_material=field('시험재'), cb_type=field('출고'), ent_user=field('김'),
            ent_qty=field('1,200.5'), ent_note=field('작업'), cb_warehouse=field('B'),
            cb_trans_site=field('중앙'), sites=['중앙'], users=['김'], due=Mock(),
            materials_df=pd.DataFrame([item]), transactions_df=pd.DataFrame(),
            _transaction_item=lambda: item, _equipment_item=lambda row: False,
            update_stock_view=Mock(), update_transaction_view=Mock(), update_material_combo=Mock(),
            on_material_selected=Mock(), save_data=Mock(return_value=True), show_error_dialog=Mock())

    @patch('site_apps.central.src.views.inout_view.messagebox')
    def test_invalid_quantity_never_changes_inventory(self, messages):
        for value in ('', '-3', '0', 'NaN', 'inf', '1,2'):
            self.app.ent_qty.get.return_value = value
            InoutViewMixin.add_transaction(self.app)
        self.assertEqual(messages.showwarning.call_count, 6)
        self.app.save_data.assert_not_called()
        self.assertEqual(self.app.materials_df.iloc[0]['창고'], 'A')

    @patch('site_apps.central.src.views.inout_view.messagebox')
    def test_repeat_can_be_cancelled_or_confirmed(self, messages):
        app = self.app
        messages.askyesno.side_effect = [False, True]
        self.assertTrue(InoutViewMixin.add_transaction(app))
        app.ent_qty.delete.reset_mock()
        InoutViewMixin.add_transaction(app)
        app.ent_qty.delete.assert_not_called()
        self.assertEqual(app.transactions_df['Quantity'].tolist(), [-1200.5])
        self.assertTrue(InoutViewMixin.add_transaction(app))
        self.assertEqual(app.save_data.call_count, 2)

    @patch('site_apps.central.src.views.inout_view.messagebox')
    def test_refresh_error_is_not_a_save_failure(self, messages):
        self.app.update_stock_view.side_effect = RuntimeError('화면 오류')
        self.assertTrue(InoutViewMixin.add_transaction(self.app))
        self.assertEqual(len(self.app.transactions_df), 1)
        messages.showwarning.assert_called_once()
        self.app.show_error_dialog.assert_not_called()

    @patch('site_apps.central.src.views.inout_view.messagebox')
    def test_new_item_and_transaction_roll_back_together(self, messages):
        app = self.app
        app.cb_material.get.return_value = '새 자재'
        app._transaction_item = lambda: None
        app.transaction_choices = []
        def register(name, persist):
            self.assertFalse(persist)
            app.materials_df.loc[1] = [8, name, 'B']
            return 8
        app.register_new_material = register
        app.save_data.return_value = False
        InoutViewMixin.add_transaction(app)
        self.assertEqual(app.materials_df['MaterialID'].tolist(), [7])
        self.assertTrue(app.transactions_df.empty)
        messages.showerror.assert_called_once()
