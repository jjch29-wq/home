from copy import deepcopy
from pathlib import Path
import sys
import unittest
from tkinter import ttk
from types import SimpleNamespace

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services.inspection_review import compare_month, monthly_totals
from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.views.inspection_review import open_review


DAY = '2026-12-15'


def usage(method, value, **kwargs):
    return dict(Date=DAY, 검사방법=method, 검사량=value, Unit='매' if method == 'RT' else 'M',
                EntryTime='10:00', Site='A', **kwargs)


class InspectionReviewTests(unittest.TestCase):
    def test_retest_supplier_rows_and_report_correction(self):
        rep = usage('RT', 0, 검사구분='REP', 재검사매수=2)
        frame = pd.DataFrame([usage('RT', 10), rep, dict(rep, 회사코드='B')])
        history = {DAY: {'ndt_results': [
            {'검사방법': 'RT', 'Joint No.': 'A1', 'RT_OR': 10, '관경': '80A'},
            {'검사방법': 'RT', 'Joint No.': 'A1R', 'RT_OR': 2, '관경': '80A'}],
            'qty_data': {'RT_80A이하': {'금일작업': '10'}, 'RT_소계': {'금일작업': '10'}}}}
        original = deepcopy(history)
        row, = compare_month(frame, history, '2026-12')
        self.assertEqual(history, original)
        self.assertEqual(row.values, [12, 12, 12])
        self.assertIn('보정', row.status)

    def test_paut_night_and_day_without_subtotal(self):
        frame = pd.DataFrame([usage('PAUT', 1.1234), usage('PAUT', 2)])
        history = {DAY: {'ndt_results': [{'검사방법': 'PAUT', 'PAUT': 3.1234}],
                         'qty_data': {'PAUT_250A': {'금일작업': 1.1234},
                                      'PAUT_250A-야간': {'금일작업': 2},
                                      'PAUT_소계': {'금일작업': 3.1234}}}}
        row, = compare_month(frame, history, '2026-12')
        self.assertEqual(row.status, '일치')
        self.assertAlmostEqual(row.values[2], 3.1234)
        self.assertEqual(compare_month(frame, history, '2026-11'), [])

    def test_daily_differences_cannot_cancel_each_other(self):
        second = '2026-12-16'
        frame = pd.DataFrame([usage('MT', 2), dict(usage('MT', 4), Date=second)])
        data = {'ndt_results': [{'검사방법': 'MT', 'MT': 3}], 'qty_data': {'MT_전체(주간)': {'금일작업': 3}}}
        rows = compare_month(frame, {DAY: data, second: data}, '2026-12')
        self.assertEqual(monthly_totals(rows)['MT'], [6, 6, 6])
        self.assertEqual([r.status for r in rows], ['수량 차이'] * 2)

    def test_missing_source_and_invalid_units(self):
        frame = pd.DataFrame([dict(usage('PT', 2), Unit='개'), usage('MT', 5)])
        rows = compare_month(frame, {}, '2026-12')
        self.assertIn('작업일보 없음', rows[0].status)
        self.assertIn('단위 확인', rows[1].status)
        self.assertIsNone(rows[1].values[0])

    def test_composite_unit_requires_review_even_when_numbers_match(self):
        frame = pd.DataFrame([dict(usage('PT', 2), Unit='P,M,I/D')])
        history = {DAY: {'ndt_results': [{'검사방법': 'PT', 'PT': 2}],
                         'qty_data': {'PT_전체(야간)': {'금일작업': 2}}}}
        row, = compare_month(frame, history, '2026-12')
        self.assertEqual(row.values, [2, 2, 2])
        self.assertEqual(row.status, '복합 단위 확인')

    def test_dialog_shows_selected_day_and_original_details(self):
        root = create_root()
        self.addCleanup(root.destroy)
        root.withdraw()
        root._selected_date_key = lambda: DAY
        root.main_app = SimpleNamespace(daily_usage_df=pd.DataFrame([usage('MT', 5)]))
        root.load_history = lambda: {}
        win = open_review(root)
        win.update_idletasks()
        body = win.winfo_children()[0]
        trees = [c for box in body.winfo_children() for c in box.winfo_children() if isinstance(c, ttk.Treeview)]
        self.assertEqual(trees[1].item('0', 'values')[0], DAY)
        details = next(c for c in body.winfo_children() if c.winfo_class() == 'Text')
        self.assertIn('일일 작업 [0]', details.get('1.0', 'end'))
