from datetime import date
from pathlib import Path
import sys
from tkinter import ttk
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.models.stock_review import review_stock
from site_apps.central.src.views.stock_review import open_stock_review
from site_apps.central.src.tk_startup import create_root
from test_central_stock_calculation import fixture


TODAY = date(2026, 12, 30)
FILM = dict(MaterialID='1', 품목명='Carestream film', 수량=20, 재고하한=10)
USE = dict(MaterialID='1', Date='2026-12-30', Site='A', FilmCount=6, 검사방법='RT')
AUTO = dict(MaterialID='1', Date='2026-12-30', Site='A', Quantity=-6, Type='OUT', Note='현장 사용 (자동 차감)')


class StockReviewTests(unittest.TestCase):
    def test_manual_and_auto_are_distinct_and_projection_matches(self):
        app = fixture([FILM], [AUTO, dict(AUTO, Type='IN', Quantity=4, Note=''),
                               dict(AUTO, Quantity=-3, Note='')], [USE])
        before = [f.copy() for f in (app.transactions_df, app.daily_usage_df, app.materials_df)]
        (row,), (entry,) = review_stock(app, TODAY)
        self.assertEqual((row['current_stock'], row['recent'], row['last_in']), (15, 6, '2026-12-30'))
        self.assertEqual(row['flags'], ['30일 내 하한 예상'])
        self.assertEqual((entry['manual'], entry['auto'], entry['used'], entry['flags']), (3, 6, 6, []))
        for old, current in zip(before, (app.transactions_df, app.daily_usage_df, app.materials_df)):
            self.assertTrue(old.equals(current))

    def test_different_sites_cannot_offset(self):
        app = fixture([FILM], [dict(AUTO, Site='B')], [USE])
        _, entries = review_stock(app, TODAY)
        self.assertEqual([e['flags'] for e in entries], [['자동 차감 차이']] * 2)

    def test_deleted_or_changed_usage_does_not_deduct_old_auto_records(self):
        for transactions, usage, expected, note in [
                ([AUTO], [], 20, '삭제'), ([AUTO, AUTO], [USE], 14, '중복'),
                ([AUTO], [dict(USE, FilmCount=8)], 12, '수량 변경')]:
            with self.subTest(note=note):
                (row,), (entry,) = review_stock(fixture([FILM], transactions, usage), TODAY)
                self.assertEqual(row['current_stock'], expected)
                self.assertIn(note, entry['notes'][-1])

    def test_non_auto_material_and_old_usage(self):
        app = fixture([dict(FILM, 품목명='film')], [], [dict(USE, Date='2026-11-30')])
        (row,), (entry,) = review_stock(app, TODAY)
        self.assertEqual((row['recent'], entry['used'], entry['expected'], entry['flags']), (0, 6, 0, []))

    def test_chemical_company_isolation_and_unassigned(self):
        mats = [dict(MaterialID=code, 품목명='세척제', 수량=25, 회사코드=code) for code in ('A', 'B')]
        chemical = dict(MaterialID='', Date='2026-12-30', Site='A', 검사방법='MT', NDT_세척제=6)
        app = fixture(mats, [dict(AUTO, MaterialID='B')], [chemical, dict(chemical, 회사코드='B')])
        rows, entries = review_stock(app, TODAY)
        self.assertEqual([r['current_stock'] for r in rows], [25, 19])
        self.assertEqual(next(e for e in entries if e['mid']=='B')['flags'], [])
        self.assertEqual(next(e for e in entries if not e['mid'])['flags'], ['품목 미연결'])

    def test_negative_inventory_and_orphan_transaction(self):
        app = fixture([dict(FILM, 수량=1)], [dict(AUTO, MaterialID='old')], [USE])
        (row,), entries = review_stock(app, TODAY)
        self.assertIn('음수 재고', row['flags'])
        self.assertIn('품목 미연결', entries[0]['flags'])

    def test_review_window_and_filter(self):
        app = fixture([FILM], [AUTO], [USE])
        app.root = create_root()
        self.addCleanup(app.root.destroy)
        app.root.withdraw()
        win = open_stock_review(app)
        win.update_idletasks()
        def walk(widget):
            for child in widget.winfo_children():
                yield child
                yield from walk(child)
        trees = [c for c in walk(win) if isinstance(c, ttk.Treeview)]
        self.assertEqual([len(t.get_children()) for t in trees], [1, 1])
        next(c for c in walk(win) if isinstance(c, ttk.Entry)).insert(0, 'missing')
        self.assertEqual([len(t.get_children()) for t in trees], [0, 0])
