from datetime import date
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import time
from tkinter import ttk
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services.work_overview import collect_overview, snapshot
from site_apps.central.src.services.monthly_template import remember_monthly_output
from site_apps.central.src.views.work_overview import open_overview
from site_apps.central.src.tk_startup import create_root


def fixture():
    return SimpleNamespace(
        daily_usage_df=pd.DataFrame([dict(Date='2026-12-01', Site='A', 검사방법='RT',
                                          검사량=5, Unit='매', MaterialID='F'),
                                     dict(Date='2026-11-01', Site='A', 검사방법='RT',
                                          검사량=1, Unit='매', MaterialID='F')]),
        materials_df=pd.DataFrame([dict(MaterialID='F', 품목명='Carestream film', 수량=7)]),
        budget_df=pd.DataFrame(), settings_df=pd.DataFrame(), transactions_df=pd.DataFrame(),
        get_base_salaries=lambda: {})


def sources(data, *, strict):
    assert strict
    return ({}, data.daily_usage_df, data.materials_df, data.budget_df, data.settings_df, [], {}, {}, {})


class WorkOverviewTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        pref = patch('site_apps.central.src.services.monthly_template._preference', return_value=self.folder/'pref.txt')
        pref.start()
        self.addCleanup(pref.stop)

    def test_month_and_inventory_have_separate_scopes(self):
        app = fixture()
        data = snapshot(app)
        app.daily_usage_df.loc[0, 'Date'] = '2026-11-01'
        result = collect_overview(data, '2026-12', sources)
        self.assertEqual(result['log'][2], ['2026-12-01'])
        self.assertEqual(result['inspection'][1], '1건')
        self.assertEqual(result['unbilled'][1], '0일')
        self.assertEqual(result['stock'][1], '1품목')
        self.assertEqual(result['ledger'][1], '2건')
        self.assertEqual(result['report'][1], '출력 기록 없음')

    def test_history_failure_does_not_hide_stock_or_show_false_zero(self):
        def broken(*args, **kwargs):
            raise OSError('자료 확인')
        result = collect_overview(snapshot(fixture()), '2026-12', broken)
        self.assertEqual(result['log'][1], '조회 실패')
        self.assertEqual(result['stock'][1], '1품목')

    def test_output_path_is_month_specific_and_detects_moves(self):
        path = self.folder / 'result.xlsx'
        path.touch()
        remember_monthly_output('2026-12', path)
        data = snapshot(fixture())
        self.assertEqual(collect_overview(data, '2026-12', sources)['report'][1], '파일 있음')
        self.assertEqual(collect_overview(data, '2026-11', sources)['report'][1], '출력 기록 없음')
        path.unlink()
        self.assertEqual(collect_overview(data, '2026-12', sources)['report'][1], '파일 확인')

    def test_overview_separates_failed_queries_and_filters_completed_items(self):
        app = fixture()
        app.root = create_root()
        self.addCleanup(app.root.destroy)
        app.root.withdraw()
        result = {
            'log': ('일보', '0일', [], 'log', False),
            'inspection': ('검사', '2건', ['A', 'B'], 'inspection', True),
            'stock': ('재고', '조회 실패', ['읽기 오류'], 'stock', True),
        }
        with patch('site_apps.central.src.views.work_overview.collect_overview', return_value=result):
            body = open_overview(app).winfo_children()[0]
            tree = next(w for w in body.winfo_children() if isinstance(w, ttk.Treeview))
            end = time.monotonic() + 5
            while not tree.get_children() and time.monotonic() < end:
                app.root.update()
                time.sleep(.01)
            self.assertEqual(tree.get_children(), ('stock', 'inspection', 'log'))
            self.assertEqual(tree.selection(), ('stock',))
            toggle = next(w for f in body.winfo_children() for w in f.winfo_children()
                          if isinstance(w, ttk.Checkbutton))
            tree.selection_set('inspection')
            toggle.invoke()
            self.assertEqual(tree.get_children(), ('stock', 'inspection'))
            self.assertEqual(tree.selection(), ('inspection',))
            toggle.invoke()
            self.assertIn('log', tree.get_children())

    def test_async_window_and_navigation_preserve_editor(self):
        app = fixture()
        app.root = create_root()
        self.addCleanup(app.root.destroy)
        app.root.withdraw()
        app.notebook = ttk.Notebook(app.root)
        editor = ttk.Entry(app.notebook)
        editor.insert(0, '입력중')
        app.notebook.add(editor, text='입력')
        page = ttk.Frame(app.notebook)
        app.notebook.add(page, text='작업/감독일보')
        with patch('site_apps.central.src.views.work_overview.load_dashboard_sources', sources):
            win = open_overview(app)
            self.assertIs(win, open_overview(app))
            body = win.winfo_children()[0]
            tree = next(w for w in body.winfo_children() if isinstance(w, ttk.Treeview))
            end = time.monotonic()+5
            while not tree.get_children() and time.monotonic() < end:
                app.root.update()
                time.sleep(.01)
            self.assertIn('log', tree.get_children())
            tree.selection_set('log')
            app.root.update()
            button = next(w for f in body.winfo_children() for w in f.winfo_children()
                          if isinstance(w, ttk.Button) and '열기' in w.cget('text'))
            button.invoke()
        self.assertEqual(app.notebook.select(), str(page))
        self.assertEqual(editor.get(), '입력중')
