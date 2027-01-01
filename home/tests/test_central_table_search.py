from pathlib import Path
import sys
from tkinter import ttk
import unittest

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.app import MaterialManager
from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.views.table_search import search_rows


class TableSearchTests(unittest.TestCase):
    def setUp(self):
        root = create_root()
        root.withdraw()
        self.addCleanup(root.destroy)
        app = self.app = MaterialManager.__new__(MaterialManager)
        app.root = root
        app.theme_bg = '#EEEEEE'
        app.tab_config = {}
        app.materials_df = pd.DataFrame()
        app.get_material_display_name = lambda i: {'a': '필름 A', 'b': '필름 B'}.get(i, '')

    def test_literal_words_across_columns_preserve_source_indices(self):
        df = pd.DataFrame({'Site': ['서울', '부산'], 'Note': ['[RT]', None],
                           'MaterialID': ['a', 'b']}, index=[22, 41])
        result = search_rows(df, '  [rt]   서울 필름 ', ('Site', 'Note'), self.app.get_material_display_name)
        self.assertEqual(result.index.tolist(), [22])
        self.assertEqual(list(df), ['Site', 'Note', 'MaterialID'])

    def test_daily_equipment_worker_and_material_are_independent(self):
        app = self.app
        app.tab_daily_usage_query = ttk.Frame(app.root)
        app.daily_usage_df = pd.DataFrame([
            dict(Date='2026-02-01', Site='센터', MaterialID='a', User='홍 길동', 보조장비='RT-21'),
            dict(Date='2026-02-02', Site='강남', MaterialID='b', User='김', 장비명='UT-22'),
        ], index=[13, 27])
        app.update_recent_entries_view = lambda: None
        app.setup_daily_usage_query_tab()
        app.ent_daily_end_date.set_date('2026-12-31')
        tree = app.daily_usage_tree

        def tags():
            app.update_daily_usage_view()
            return [tree.item(i, 'tags')[0] for i in tree.get_children()]

        app.cb_daily_filter_equipment.set('rt-21')
        self.assertEqual(tags(), ['13', 'total'])
        app.cb_daily_filter_equipment.set('전체')
        app.cb_daily_filter_worker.set('홍길')
        self.assertEqual(tags(), ['13', 'total'])
        app.cb_daily_filter_worker.set('전체')
        app.cb_daily_filter_material.set('필름')
        self.assertEqual(tags(), ['27', '13', 'total'])
        app.daily_search.insert(0, '강남 ut-22')
        self.assertEqual(tags(), ['27', 'total'])
        app.cb_daily_filter_equipment.set('rt-21')
        self.assertEqual(tags(), [])

    def test_transaction_search_and_sort_keep_original_keys(self):
        app = self.app
        app.transactions_df = pd.DataFrame([
            dict(Date='2026-03-02', Site='센터', MaterialID='a', Quantity=12, Note='자재'),
            dict(Date='2026-03-01', Site='강남', MaterialID='b', Quantity=2, Note='반납'),
        ], index=[11, 99])
        app.get_material_name_only = app.get_material_display_name
        app.get_material_info = lambda mid: {}
        app._is_consumable_material = lambda *args: True
        tree = app.inout_tree = ttk.Treeview(app.root, columns=(
            '날짜 현장 구분 품목명 장비명 수량 세척제 침투제 현상제 백색페인트 흑색자분 SN 규격 창고 담당자 비고 검사비'.split()))
        app.trans_search = ttk.Entry(app.root)
        app.cb_trans_filter_site = ttk.Combobox(app.root)
        app.trans_count = ttk.Label(app.root)
        app.trans_search.insert(0, '반납 필름')
        app.update_transaction_view()
        self.assertEqual(len(tree.get_children()), 1)
        self.assertEqual(tree.item(tree.get_children()[0], 'tags'), ('99', 'TRANS'))
        app.trans_search.delete(0, 'end')
        app.cb_trans_filter_site.set('센터')
        app.update_transaction_view()
        self.assertIn('강남', app.cb_trans_filter_site['values'])
        app.cb_trans_filter_site.set('전체')
        app.update_transaction_view()
        app.treeview_sort_column(tree, '수량', False)
        self.assertEqual([tree.item(i, 'tags')[0] for i in tree.get_children()], ['99', '11'])

    def test_history_rebuilds_lookup_for_changed_and_legacy_materials(self):
        app = self.app
        app.transactions_df = pd.DataFrame([
            dict(Date='2026-03-01', MaterialID='7.0', Quantity=2),
            dict(Date='2026-03-02', MaterialID='7', Quantity=1),
        ], index=[18, 32])
        app.materials_df = pd.DataFrame([
            dict(MaterialID=7, 품목명='필름', SN='A'),
            dict(MaterialID='7.0', 품목명='다른 품목', SN='B'),
        ])
        app._is_consumable_material = lambda *args: True
        tree = app.inout_tree = ttk.Treeview(app.root, columns=(
            '날짜 현장 구분 품목명 장비명 수량 세척제 침투제 현상제 백색페인트 흑색자분 SN 규격 창고 담당자 비고 검사비'.split()))
        app.update_transaction_view()
        self.assertEqual([tree.set(i, 'SN') for i in tree.get_children()], ['A', 'A'])
        app.materials_df.at[0, '품목명'] = '새 필름'
        app.update_transaction_view()
        self.assertEqual([tree.set(i, '품목명') for i in tree.get_children()], ['새 필름', '새 필름'])
        self.assertEqual([tree.item(i, 'tags')[0] for i in tree.get_children()], ['32', '18'])
        from unittest.mock import patch
        with patch.object(tree, 'insert', side_effect=ValueError('invalid row')):
            self.assertIs(app.update_transaction_view(), False)
