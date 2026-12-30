from pathlib import Path
import sys
from types import SimpleNamespace
from tkinter import ttk
import unittest
from unittest.mock import patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services.pnl_review import budget_comparison, monthly_changes, review_issues
from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.views.pnl_review import open_pnl_review


def day(key, **changes):
    row = dict(date=key, is_confirmed=True, provisional=False, revenue=1000, regular_labor=100,
               ot_cost=30, material_cost=50, expense_cost=100, depreciation_cost=25,
               indirect_cost=15, worker_count=1, outsource_cost=50, direct_cost=305)
    return {**row, **changes}


class PnlReviewTests(unittest.TestCase):
    def test_cost_increases_reduce_profit_and_outsource_is_not_counted_twice(self):
        rows = [day('2026-12-31'), day('2027-01-01', revenue=1200, ot_cost=50, expense_cost=150, outsource_cost=100)]
        jan, dec = monthly_changes(rows, False)
        self.assertEqual((dec[2], jan[2]), (320, 390))
        self.assertEqual(sum(v[-1] for v in jan[-1]), jan[3] - dec[3])
        self.assertIn(('경비(외주 포함)', 100, 150, -50), jan[-1])

    def test_missing_month_not_assumed_zero(self):
        rows = [day('2026-09-01'), day('2026-11-02'), day('2026-10-01', is_confirmed=False, provisional=True)]
        self.assertFalse(monthly_changes(rows, False)[0][-1])
        self.assertEqual(monthly_changes(rows, True)[1][4], 1)

    def test_saved_budget_and_missing_amount(self):
        record = dict(Revenue=500, LaborCost=100, MaterialCost=50, Expense=20, OutsourceCost=0,
                      Actual_Revenue=450, Actual_LaborCost=110, Actual_MaterialCost=20,
                      Actual_Expense=20, Actual_OutsourceCost=15)
        rows = budget_comparison(record)
        self.assertEqual(rows[3][4:], (None, '예산 초과'))
        self.assertEqual(rows[4][1:4], (170, 165, -5))
        self.assertEqual(rows[-1][1:4], (330, 285, -45))
        record['Actual_LaborCost'] = float('nan')
        self.assertIsNone(budget_comparison(record)[4][2])

    def test_pricing_and_unlogged_checks(self):
        rows = [day('2026-12-01', pricing_issues=['RT 단가 0원'], direct_cost=0,
                    material_details=[('일지', '필름', 5, 1, 0, 0)]),
                day('2026-11-01', is_confirmed=False)]
        report = dict(daily_rows=rows)
        self.assertEqual({r[1] for r in review_issues(report, '2026-12')}, {'기성 단가', '원가', '재료비'})
        self.assertIn('감독일보', [r[1] for r in review_issues(report, '전체')])

    def test_window_and_link(self):
        root = create_root()
        self.addCleanup(root.destroy)
        root.withdraw()
        notebook = ttk.Notebook(root)
        dash, target = ttk.Frame(notebook), ttk.Frame(notebook)
        notebook.add(dash, text='대시보드')
        notebook.add(target, text='기성 정산 (NDT)')
        dash.main_app = SimpleNamespace(notebook=notebook)
        dash.include_indirect_var = dash.include_unlogged_var = SimpleNamespace(get=lambda: False)
        dash.month_var = SimpleNamespace(get=lambda: '전체')
        dash._load_sources = lambda: ({}, None, None, pd.DataFrame([{'Site':'A'}]), None, [], {}, {}, {})
        report = dict(daily_rows=[day('2026-12-01', pricing_issues=['단가 0원'])], available_months=['2026-12'])
        with patch('site_apps.central.src.views.pnl_review.build_pnl_report', return_value=report):
            win = open_pnl_review(dash)
            win.update_idletasks()
        def walk(parent):
            for child in parent.winfo_children():
                yield child
                yield from walk(child)
        trees = [c for c in walk(win) if isinstance(c, ttk.Treeview)]
        self.assertEqual([len(t.get_children()) for t in trees], [1, 7, 1, 0])
        trees[0].selection_set(trees[0].get_children()[0])
        next(c for c in walk(win) if isinstance(c, ttk.Button) and c.cget('text') == '선택 화면 열기').invoke()
        self.assertEqual(notebook.select(), str(target))
