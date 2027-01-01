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

    def test_month_end_uses_prior_balance_and_excludes_future_work(self):
        from site_apps.central.src.services.work_overview import month_quantities
        key = 'MT_전체(주간)'
        def daily(opening, work):
            return {'qty_data': {key: {'전일누계': opening, '금일작업': work, '총누계': opening + work}},
                    'ndt_results': [{'검사방법': 'MT', '업체': 'A', 'MT': work}]}
        history = {'2026-11-30': daily(0, 5), '2026-12-01': daily(5, 2), '2027-01-01': daily(7, 20)}
        issues, excess = month_quantities(history, '2026-12', {key: '6'})
        self.assertEqual(issues, [])
        self.assertEqual(len(excess), 1)
        self.assertIn('7 / 6', excess[0])
        history['2026-12-01'] = daily(0, 2)
        issues, _ = month_quantities(history, '2026-12', {})
        self.assertTrue(any('2026-11-30 총누계' in line for line in issues))

    def test_photos_match_day_and_method_not_joint_count(self):
        from site_apps.central.src.services.work_overview import photo_findings
        from site_apps.central.src.services.inspection_review import Comparison
        day = '2026-12-01'
        checks = [Comparison(day, method, [None, 2, 2]) for method in ('RT', 'MT', 'PT')]
        checks.append(Comparison(day, 'PAUT', [None, 0, None]))
        (self.folder / 'rt.jpg').touch()
        history = {day: {'process_photos': [{'process': 'RT', 'file_path': 'rt.jpg'},
                                            {'process': 'MT', 'file_path': 'lost.jpg'}]},
                   '2026-11-30': {'process_photos': [{'process': 'PT', 'file_path': 'rt.jpg'}]}}
        issues = photo_findings(history, '2026-12', checks, self.folder / 'history.json')
        self.assertEqual(len(issues), 2)
        self.assertIn('MT · 사진 2 · 사진 파일 없음', issues[0])
        self.assertIn('PT · 사진 미등록', issues[1])

    def test_month_and_inventory_have_separate_scopes(self):
        app = fixture()
        data = snapshot(app)
        app.daily_usage_df.loc[0, 'Date'] = '2026-11-01'
        result = collect_overview(data, '2026-12', sources)
        self.assertEqual(result['log'][2], ['2026-12-01'])
        self.assertEqual(result['quantity'][1], '자료 없음')
        self.assertEqual(result['photos'][1], '1건')
        self.assertEqual(result['inspection'][1], '1건')
        self.assertEqual(result['unbilled'][1], '0일')
        self.assertEqual(result['stock'][1], '1품목')
        self.assertEqual(result['ledger'][1], '2건')
        self.assertEqual(result['report'][1], '출력 기록 없음')

    def test_overview_metrics_do_not_carry_over_to_empty_or_failed_month(self):
        metrics = {}
        data = snapshot(fixture())
        collect_overview(data, '2026-12', sources, metrics=metrics)
        self.assertEqual(metrics['displayed_unlogged_days'], 1)
        self.assertEqual(metrics['profit'], -5000)
        self.assertIsNone(metrics['margin_pct'])
        collect_overview(data, '2025-02', sources, metrics=metrics)
        self.assertEqual(metrics['work_days'], 0)
        failed = collect_overview(data, '2026-12', lambda *a, **kw: (), metrics=metrics)
        self.assertFalse(metrics)
        self.assertEqual(len(failed), 12)
        for key in ('cost', 'rates', 'unbilled'):
            self.assertEqual(failed[key][1], '조회 실패')

    def test_empty_month_has_no_false_success(self):
        result = collect_overview(snapshot(fixture()), '2025-02', sources)
        for key in ('log', 'claims', 'inspection', 'photos', 'unbilled', 'rates', 'cost'):
            self.assertEqual(result[key][1], '자료 없음', key)
        self.assertEqual(result['stock'][1], '1품목')
        self.assertEqual(result['ledger'][1], '2건')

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
            'quantity': ('누계', '자료 없음', ['미저장'], 'log', True),
            'stock': ('재고', '조회 실패', ['읽기 오류'], 'stock', True),
        }
        with patch('site_apps.central.src.views.work_overview.collect_overview', return_value=result):
            body = open_overview(app).winfo_children()[0]
            tree = next(w for w in body.winfo_children() if isinstance(w, ttk.Treeview))
            end = time.monotonic() + 5
            while not tree.get_children() and time.monotonic() < end:
                app.root.update()
                time.sleep(.01)
            self.assertEqual(tree.get_children(), ('stock', 'inspection', 'quantity', 'log'))
            self.assertEqual(tree.selection(), ('stock',))
            progress = next(w for w in body.winfo_children() if isinstance(w, ttk.Progressbar))
            self.assertAlmostEqual(progress['value'], 100 / 3)
            cards = [w for f in body.winfo_children() for w in f.winfo_children()
                     if w.winfo_class() == 'Button']
            cards[2].invoke()
            self.assertEqual(tree.get_children(), ('quantity',))
            cards[2].invoke()
            self.assertEqual(len(tree.get_children()), 4)
            toggle = next(w for f in body.winfo_children() for w in f.winfo_children()
                          if isinstance(w, ttk.Checkbutton) and '이상 없음 숨기기' in w.cget('text'))
            tree.selection_set('inspection')
            toggle.invoke()
            self.assertEqual(tree.get_children(), ('stock', 'inspection', 'quantity'))
            self.assertEqual(tree.selection(), ('inspection',))
            toggle.invoke()
            self.assertIn('log', tree.get_children())
            monthly = next(w for f in body.winfo_children() for w in f.winfo_children()
                           if isinstance(w, ttk.Checkbutton) and '월 마감' in w.cget('text'))
            monthly.invoke()
            self.assertEqual(tree.get_children(), ('inspection', 'quantity', 'log'))
            cards[0].invoke()
            self.assertFalse(tree.get_children())
            self.assertAlmostEqual(progress['value'], 100 / 3)

    def test_month_selection_rollover_and_batch(self):
        app = fixture()
        app.root = create_root()
        self.addCleanup(app.root.destroy)
        app.root.withdraw()
        with patch('site_apps.central.src.views.work_overview.collect_overview', return_value={}) as query, \
                patch('site_apps.central.src.views.batch_reports.open_batch') as batch:
            win = open_overview(app)
            body = win.winfo_children()[0]
            controls = [w for frame in body.winfo_children() for w in frame.winfo_children()]
            year, month = [w for w in controls if isinstance(w, ttk.Combobox)]
            buttons = {w.cget('text'): w for w in controls if isinstance(w, ttk.Button)}

            def check(expected):
                end = time.monotonic() + 5
                while month.instate(['disabled']) and time.monotonic() < end:
                    app.root.update()
                    time.sleep(.01)
                self.assertTrue(month.instate(['readonly', '!disabled']))
                self.assertEqual(query.call_args.args[1], expected)

            y = date.today().year
            check(date.today().strftime('%Y-%m'))
            year.set(f'{y+1}년')
            year.event_generate('<<ComboboxSelected>>')
            check(f'{y+1}-{date.today().month:02d}')
            month.current(0)
            month.event_generate('<<ComboboxSelected>>')
            check(f'{y+1}-01')
            buttons['◀'].invoke()
            check(f'{y}-12')
            buttons['일괄 출력'].invoke()
            batch.assert_called_once_with(app, win, f'{y}-12')
            buttons['▶'].invoke()
            check(f'{y+1}-01')
            buttons['이번 달'].invoke()
            check(date.today().strftime('%Y-%m'))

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
        app.tab_daily_work_log = page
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
