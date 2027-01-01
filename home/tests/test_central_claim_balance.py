from decimal import Decimal
from pathlib import Path
import sys
import unittest
from tempfile import TemporaryDirectory

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services.billing_claim_history import claim_snapshot
from site_apps.central.src.services.claim_balance import reconcile, status, summary, write_balance


class BalanceTest(unittest.TestCase):
    def setUp(self):
        self.record = dict(date='2026-12-01', company='A', section='Sec.01', line='L1',
                           work_time='일반', material_type='MT', ndt_type='MT', qty='1.125')
        self.prior = {'1': claim_snapshot([self.record])}
        item = {'검사방법': 'MT', '업체': 'A', '구간': 'Sec.01', '라인번호': 'L1', 'MT': '3.125'}
        self.history = {day: {'ndt_results': [item]} for day in ('2026-11-30', '2026-12-01', '2027-01-01')}

    def test_partial_and_work_month(self):
        rows, gaps = reconcile(self.history, self.prior, [], 2, '2026-12', False)
        self.assertEqual(gaps, [])
        row, = rows
        self.assertEqual(row.remaining, Decimal('2'))
        self.assertEqual(status(row, gaps), '미청구 후보')
        self.assertIn('2.0000 m', summary(rows, gaps))
        all_rows, _ = reconcile(self.history, self.prior, [], 2, '2026-12', True)
        self.assertEqual(len(all_rows), 2)

    def test_overlap_excluded_and_excess_signed(self):
        rows, gaps = reconcile(self.history, self.prior, [self.record], 2, '2026-12', False)
        self.assertEqual(status(rows[0], gaps), '중복·구분 확인')
        self.assertIn('0.0000 m', summary(rows, gaps))
        rows, gaps = reconcile(self.history, {}, [dict(self.record, qty=4)], 1, '2026-12', False)
        self.assertEqual(status(rows[0], gaps), '초과')
        self.assertEqual(rows[0].remaining, Decimal('-.875'))

    def test_missing_and_invalid_rounds(self):
        rows, gaps = reconcile(self.history, self.prior, [], 3, '2026-12', False)
        self.assertEqual(gaps, ['2'])
        self.assertEqual(status(rows[0], gaps), '이력 확인')
        with self.assertRaises(ValueError):
            reconcile(self.history, self.prior, [], 1, '2026-12', False)

    def test_workbook_has_numeric_totals(self):
        rows, gaps = reconcile(self.history, self.prior, [self.record], 2, '2026-12', False)
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'result.xlsx'
            write_balance(path, '제2회', rows, gaps)
            wb = openpyxl.load_workbook(path)
            self.assertEqual([cell.value for cell in wb.active[5][4:9]], [3.125, 1.125, 1.125, 2.25, .875])
            wb.close()

    def test_open_balance_ui_filters_search_and_clean_teardown(self):
        import json
        import time
        import tkinter as tk
        from tkinter import ttk
        from unittest.mock import patch
        from site_apps.central.src.views.claim_balance import open_balance

        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f'Tk display unavailable: {exc}')
        root.withdraw()
        try:
            with TemporaryDirectory() as folder:
                hist_file = Path(folder) / 'daily_work_history.json'
                history = {
                    '2026-12-01': {
                        'ndt_results': [
                            {'검사방법': 'MT', '업체': 'GS네오텍', '구간': 'Sec.01', '라인번호': 'L-100', 'MT': '5.0000'},
                            {'검사방법': 'PAUT', '업체': '다림건설(주)', '구간': 'Sec.02', '라인번호': 'L-200', '관경': '300A', 'PAUT': '10.0000'},
                        ]
                    }
                }
                hist_file.write_text(json.dumps(history, ensure_ascii=False), encoding='utf-8')

                editor = ttk.Frame(root)
                editor.round_var = tk.IntVar(root, value=2)
                editor.claims = {'1': claim_snapshot([
                    dict(date='2026-12-01', company='GS네오텍', section='Sec.01', line='L-100',
                         work_time='일반', material_type='MT', ndt_type='MT', qty='2.0000'),
                ])}
                editor.records = [
                    dict(date='2026-12-01', company='다림건설(주)', section='Sec.02', line='L-200',
                         work_time='일반', material_type='300A 이상', ndt_type='PAUT', qty='10.0000'),
                ]

                with patch('site_apps.central.src.views.claim_balance.get_history_path', return_value=str(hist_file)):
                    win = open_balance(editor, month='2026-12')

                    # Find Treeview, filter Combobox, and search Entry inside win
                    def walk(w):
                        yield w
                        for c in w.winfo_children():
                            yield from walk(c)

                    tree = next(w for w in walk(win) if isinstance(w, ttk.Treeview))
                    picker = next(w for w in walk(win) if isinstance(w, ttk.Combobox) and '미청구 후보' in w['values'])
                    entries = [w for w in walk(win) if isinstance(w, ttk.Entry) and not isinstance(w, ttk.Combobox)]
                    search_entry = entries[0]

                    # Wait cleanly for worker thread + poll() to populate rows BEFORE closing
                    deadline = time.monotonic() + 5.0
                    while time.monotonic() < deadline and len(tree.get_children()) == 0:
                        root.update()
                        time.sleep(0.03)

                    self.assertEqual(len(tree.get_children()), 2)

                    # Filter: 미청구 후보 -> only GS네오텍 (remaining 3.0000)
                    picker.set('미청구 후보')
                    root.update()
                    self.assertEqual(len(tree.get_children()), 1)
                    first_vals = tree.item(tree.get_children()[0], 'values')
                    self.assertEqual(first_vals[0], '미청구 후보')

                    # Filter: 작성 중 -> only 다림건설(주)
                    picker.set('작성 중')
                    root.update()
                    self.assertEqual(len(tree.get_children()), 1)
                    self.assertEqual(tree.item(tree.get_children()[0], 'values')[0], '작성 중')

                    # Reset filter + search query
                    picker.set('전체')
                    search_entry.insert(0, 'L-200')
                    root.update()
                    self.assertEqual(len(tree.get_children()), 1)

                    # Clean teardown order: dialog first, then root
                    win.destroy()
                    root.update_idletasks()
        finally:
            root.destroy()
