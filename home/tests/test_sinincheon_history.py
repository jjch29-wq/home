import sys
import tkinter as tk
import unittest
from datetime import date
from pathlib import Path
from tkinter import ttk
from types import SimpleNamespace
from unittest.mock import Mock

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.views import sinincheon_history as history


class HistoryTests(unittest.TestCase):
    def setUp(self):
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        root.withdraw()
        self.addCleanup(root.destroy)
        from site_apps.central.src.views.desktop_theme import configure_application
        self.style, _ = configure_application(root, 'sinincheon')
        from site_apps.central.src.views.daily_usage_form_controller import setup_daily_usage_query_tab_impl
        from site_apps.central.src.views.daily_usage_view import update_daily_usage_view_impl
        app = self.app = SimpleNamespace(root=root, theme_bg='white', tab_daily_usage_query=ttk.Frame(root),
            site_profile=SimpleNamespace(profile_id='sinincheon', site_type='test'),
            sites=['1CC', '2CC'], vehicles=[], tab_config={},
            clean_nan=lambda value: '' if pd.isna(value) else str(value),
            get_material_display_name=str, format_worker_summary=str,
            _safe_format_datetime=lambda value, fmt: value.strftime(fmt) if hasattr(value, 'strftime') else '')
        for name in ('reset_daily_usage_filters show_column_visibility_dialog open_edit_daily_usage_dialog '
                     'open_bulk_daily_usage_date_dialog delete_daily_usage_entry save_all_daily_usage_changes '
                     'export_daily_usage_history export_all_daily_usage _show_daily_usage_note '
                     'enable_tree_column_drag _on_daily_usage_select update_recent_entries_view').split():
            setattr(app, name, Mock())
        app.daily_usage_df = pd.DataFrame([
            dict(Date='2026-12-25', Site='1CC', 차량번호='12가1234', 성적서번호='MT-01', 발주처='남부', 적용코드='AB'),
            dict(Date='2026-12-26', Site='2CC', 차량번호='22가9999', 성적서번호='PT-02', 발주처='남부', 적용코드='CD'),
            dict(Date='2027-01-01', Site='1CC', 차량번호='12가1234', 성적서번호='MT-03', 발주처='서부', 적용코드='EF'),
        ], index=[5, 8, 13])
        app.update_daily_usage_view = lambda: update_daily_usage_view_impl(app)
        setup_daily_usage_query_tab_impl(app)

    def test_resize_keeps_query_controls_visible(self):
        app = self.app
        root = app.root
        errors = []
        root.report_callback_exception = lambda kind, error, trace: errors.append(str(error))
        root.attributes('-alpha', 0)
        app.tab_daily_usage_query.pack(fill='both', expand=True)
        root.deiconify()
        app.daily_search.insert(0, '서부')
        app.cb_daily_filter_vehicle.set('1234')
        scroll = app.daily_usage_tree.cget('yscrollcommand')
        for width, height in [(1600, 800), (1024, 620), (1280, 680), (900, 600), (1600, 800)]:
            root.geometry(f'{width}x{height}+0+0')
            root.update()
            self.assertEqual(app.tab_daily_usage_query.winfo_width(), width)
            self.assertFalse(errors, errors[:2])
            for bar in (app.cb_daily_filter_site.master, app.btn_daily_save_list.master,
                        app.ent_daily_start_date.master):
                for widget in bar.winfo_children():
                    if isinstance(widget, ttk.Frame):
                        continue
                    self.assertTrue(widget.winfo_ismapped(), (width, str(widget)))
                    self.assertGreaterEqual(widget.winfo_width(), widget.winfo_reqwidth() - 1,
                                            (width, str(widget)))
            self.assertTrue(app.daily_search.winfo_ismapped())
            self.assertGreater(app.daily_usage_tree.winfo_height(), 90)
            self.assertEqual(app.daily_usage_tree.cget('yscrollcommand'), scroll)
            self.assertEqual(app.daily_search.get(), '서부')
            self.assertEqual(app.cb_daily_filter_vehicle.get(), '1234')

    def test_split_and_common_fields_resize(self):
        from site_apps.central.src.views.sinincheon_layout import adapt_common_fields, adapt_split
        root = self.app.root
        root.attributes('-alpha', 0)
        common = ttk.Frame(root)
        common.pack(fill='x')
        for index in range(9):
            ttk.Frame(common, width=105, height=30).grid(row=0, column=index)
        adapt_common_fields(common)
        pane = tk.PanedWindow(root, orient='vertical')
        pane.pack(fill='both', expand=True)
        a, b = ttk.Frame(pane), ttk.Frame(pane)
        pane.add(a, minsize=220)
        pane.add(b, minsize=240)
        adapt_split(pane, a, b)
        root.deiconify()
        for width, height in [(760, 410), (1600, 810), (760, 410)]:
            root.geometry(f'{width}x{height}+0+0')
            root.update()
            self.assertEqual(common.winfo_width(), width)
            self.assertEqual(len(common.grid_slaves(row=1)), 5 if width == 760 else 0, width)
            self.assertLess(int(pane.panecget(a, 'minsize')) + int(pane.panecget(b, 'minsize')),
                            pane.winfo_height())

    def test_calendar_opens_matching_history_and_preserves_source(self):
        from site_apps.central.src.views.sinincheon_calendar import open_calendar
        app = self.app
        app.notebook = Mock()
        before = app.daily_usage_df.copy()
        app.ent_daily_end_date.set_date(date(2026, 12, 31))
        app.daily_search.insert(0, '서부')
        app.cb_daily_filter_vehicle.set('9999')
        button = next(w for w in app.kpi_frame.winfo_children() if isinstance(w, ttk.Button))
        button.invoke()
        window = app._work_calendar
        self.assertIs(open_calendar(app), window)
        self.assertEqual(window.data.totals.records, 2)
        window.cells[date(2026, 12, 1)].invoke()
        self.assertTrue(window.day_button.instate(['disabled']))
        window.cells[date(2026, 12, 25)].invoke()
        window.day_button.invoke()
        self.assertEqual(app.ent_daily_start_date.get_date(), date(2026, 12, 25))
        self.assertEqual(app.ent_daily_end_date.get_date(), date(2026, 12, 25))
        self.assertEqual(history.conditions(app), [])
        self.assertIn('1건', app.lbl_kpi_summary.cget('text'))
        window = open_calendar(app)
        window.navigate(1)
        self.assertEqual(window.month, date(2027, 1, 1))
        window.navigate(-1)
        window.month_button.invoke()
        self.assertIn('2건', app.lbl_kpi_summary.cget('text'))
        self.assertEqual(app.ent_daily_start_date.get_date(), date(2026, 12, 1))
        self.assertEqual(app.ent_daily_end_date.get_date(), date(2026, 12, 31))
        pd.testing.assert_frame_equal(app.daily_usage_df, before)

    def test_calendar_empty_and_load_failure(self):
        from site_apps.central.src.views.sinincheon_calendar import open_calendar
        self.app.daily_usage_df = pd.DataFrame()
        window = open_calendar(self.app)
        self.assertFalse(window.data.days)
        self.assertTrue(window.day_button.instate(['disabled']))
        self.app._inventory_load_failed = True
        window.refresh()
        self.assertFalse(window.cells)
        self.assertTrue(window.month_button.instate(['disabled']))
        self.assertIn('집계 실패', window.summary.cget('text'))

    def test_calendar_leap_day_counts_and_bad_dates(self):
        from site_apps.central.src.services.sinincheon_calendar import summarize, month_range
        leap = date(2024, 2, 29)
        records = pd.DataFrame([
            dict(Date='2024.02.29', Site='1CC', 검사방법='mt', 성적서번호=' '),
            dict(Date=leap, Site='1CC', 검사방법='MT', 성적서번호='OK'),
            dict(Date='2024-02-01', Site='2CC', 검사방법='PT', 성적서번호=None),
            dict(Date='2024-03-01', Site='2CC'),
            dict(Date='invalid'),
        ])
        data = summarize(records, leap)
        self.assertEqual(month_range(leap), (date(2024, 2, 1), leap))
        self.assertEqual(data.invalid_dates, 1)
        self.assertEqual(data.totals.records, 3)
        self.assertEqual(data.totals.sites, {'1CC', '2CC'})
        self.assertEqual(data.totals.blank_reports, 2)
        self.assertEqual(data.days[leap].methods, {'MT': 2})

    def test_theme_and_toolbar(self):
        style = self.style
        self.assertEqual(style.lookup('TNotebook.Tab', 'background', ('selected',)), '#18568B')
        self.assertEqual(style.lookup('PowerTree.Treeview', 'foreground', ('selected',)), 'white')
        self.assertEqual(style.lookup('PowerTree.Treeview', 'background', ('selected',)), '#18568B')
        self.assertEqual(style.lookup('Primary.TButton', 'background', ('pressed', 'active')), '#103B60')
        self.assertEqual(style.lookup('Action.TButton', 'background', ('disabled',)), '#E9EEF3')
        bar = self.app.btn_daily_save_list.master
        roles = {btn.cget('text'): btn.cget('style') for btn in bar.winfo_children()
                 if isinstance(btn, ttk.Button)}
        self.assertEqual(roles['조회'], 'Primary.TButton')
        self.assertEqual(roles['필터 초기화'], 'Warning.TButton')
        self.assertEqual(roles['변경사항 저장'], 'Action.TButton')
        self.assertEqual(roles['선택 삭제'], 'Danger.TButton')
        self.assertEqual(roles['엑셀 내보내기'], 'Secondary.TButton')
        self.assertEqual(self.app.daily_usage_tree.cget('style'), 'PowerTree.Treeview')

    def test_period_vehicle_and_clear(self):
        app = self.app
        history.apply_period(app, 7, date(2027, 1, 1))
        self.assertEqual(app.ent_daily_start_date.get_date(), date(2026, 12, 26))
        self.assertIn('2건', app.daily_condition_status.cget('text'))
        app.cb_daily_filter_vehicle.set('1234')
        app.update_daily_usage_view()
        self.assertIn('1건', app.daily_condition_status.cget('text'))
        self.assertEqual(len(app.daily_usage_tree.get_children()), 2)  # detail plus total
        history.clear(app)
        self.assertEqual(history.conditions(app), [])
        self.assertEqual(app.ent_daily_start_date.get_date(), date(2026, 12, 26))
        self.assertIn('2건', app.daily_condition_status.cget('text'))

    def test_search_and_individual_clear(self):
        app = self.app
        history.apply_period(app, 30, date(2027, 1, 1))
        app.daily_search.insert(0, 'mt-03 서부 ef')
        app.cb_daily_filter_site.set('2CC')
        app.update_daily_usage_view()
        self.assertIn('조회 결과가 없습니다', app.daily_condition_status.cget('text'))
        history.clear(app, 'site')
        self.assertIn('1건', app.daily_condition_status.cget('text'))
        self.assertEqual(app.daily_search.get(), 'mt-03 서부 ef')
        self.assertFalse(app.daily_usage_tree.selection())
        self.assertIn('1건', app.lbl_kpi_summary.cget('text'))
        self.assertEqual(list(app.daily_usage_df.index), [5, 8, 13])

    def test_reversed_period(self):
        app = self.app
        history.apply_period(app, 1, date(2027, 1, 1))
        app.ent_daily_end_date.set_date(date(2026, 12, 31))
        app.update_daily_usage_view()
        self.assertIn('시작일', app.daily_condition_status.cget('text'))
        self.assertFalse(app.daily_usage_tree.get_children())
