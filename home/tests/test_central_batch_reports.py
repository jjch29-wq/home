"""Exercise batch scope, output isolation, and recovery without real Excel."""
from pathlib import Path
from tempfile import TemporaryDirectory
import sys
import unittest
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services import batch_reports as batch


class BatchReportsTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.history = {day: {'weather': '맑음', 'ndt_results': []} for day in (
            '2026-11-30', '2026-12-01', '2026-12-02', '2026-12-31', '2027-01-01')}
        self.jobs = list(batch.plan('2026-12', self.history, {key: ('xlsx',) for key in batch.REPORTS}))

    def test_periods(self):
        daily = [job.days[0] for job in self.jobs if job.key == 'daily']
        self.assertEqual(daily, ['2026-12-01', '2026-12-02', '2026-12-31'])
        self.assertEqual([job.days for job in self.jobs if job.key == 'weekly'],
                         [('2026-12-01', '2026-12-06'), ('2026-12-28', '2026-12-31')])
        for job in self.jobs:
            self.assertNotIn('2027-01-01', job.days)
            if job.key in ('ndt', 'cumulative'):
                self.assertIn('2026-11-30', job.days)

    def test_weekly_and_daily_workbooks(self):
        for job in self.jobs:
            if job.key not in ('weekly', 'daily', 'ndt'):
                continue
            path = self.base / (job.name + '.xlsx')
            batch.build(job, path, {'project': '시험'}, self.history, None, None)
            wb = openpyxl.load_workbook(path)
            if job.key == 'weekly':
                self.assertIn(job.days[0], wb.active['A1'].value)
                self.assertIn('시험', wb.active['A2'].value)
            elif job.key == 'daily':
                self.assertIn(job.days[0], wb.active['A5'].value)
            wb.close()

    def test_ndt_prints_all_columns_together_and_excludes_next_month(self):
        path = self.base / 'summary.xlsx'
        for day, data in self.history.items():
            data['ndt_results'] = [{'검사방법': 'MT', 'MT': '1', '라인번호': day}]
        job = next(job for job in self.jobs if job.key == 'ndt')
        batch.build(job, path, {}, self.history, None, None)
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        for sheet in wb.worksheets:
            self.assertEqual(sheet.page_setup.orientation, 'landscape')
            self.assertEqual(sheet.page_setup.fitToWidth, 1)
            self.assertEqual(sheet.page_setup.fitToHeight, 0)
            self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
            self.assertEqual(sheet.print_title_rows.replace('$', ''), '1:2')
        lines = [cell.value for cell in wb['MT']['E']]
        self.assertIn('2026-11-30', lines)
        self.assertNotIn('2027-01-01', lines)

    def test_no_overwrite(self):
        first = batch.new_folder(self.base, '2026-12')
        second = batch.new_folder(self.base, '2026-12')
        self.assertNotEqual(first, second)
        source = first / 'result.xlsx'
        source.write_bytes(b'new')
        target = second / 'result.xlsx'
        target.write_bytes(b'old')
        with self.assertRaises(FileExistsError):
            batch.copy_new(source, target)
        self.assertEqual(target.read_bytes(), b'old')

    def test_pdf_failure_does_not_discard_excel_or_stop_next_report(self):
        jobs = list(batch.plan('2026-12', self.history, {'daily': ('xlsx', 'pdf')}))
        results = []
        built = []

        def write(job, path, notify):
            built.append(job)
            if len(built) == 2:
                raise ValueError('invalid data')
            openpyxl.Workbook().save(path)

        with patch.object(batch, 'convert_pdf', side_effect=RuntimeError('Excel unavailable')):
            batch.run_batch(self.base, jobs, write, lambda _: None,
                            lambda job, path, issue: results.append((path, bool(issue))))
        self.assertEqual(built, jobs)
        self.assertEqual([failed for _, failed in results], [False, True, True, True, False, True])
        self.assertTrue(all(path.exists() != failed for path, failed in results))
        self.assertFalse(list(self.base.glob('.pmi-*')))

    def test_cumulative_daily_scope_builds_individual_pdfs_and_merged_binder_with_toc(self):
        import fitz

        jobs = list(batch.plan(
            '2026-12', self.history, {'daily': ('pdf',)}, daily_scope='cumulative'
        ))
        individual = [job for job in jobs if not job.merged]
        merged_jobs = [job for job in jobs if job.merged]
        self.assertEqual(
            [job.days[0] for job in individual],
            ['2026-11-30', '2026-12-01', '2026-12-02', '2026-12-31'],
        )
        self.assertEqual(len(merged_jobs), 1)
        self.assertEqual(merged_jobs[0].name, '작업감독일보_통합_20261130_20261231')
        self.assertEqual(merged_jobs[0].formats, ('pdf',))

        def fake_convert_pdf(source, output):
            wb = openpyxl.load_workbook(source)
            day_label = str(wb.active['A5'].value or '')
            wb.close()
            doc = fitz.open()
            page_total = 2 if '2026-12-01' in day_label else 1
            for idx in range(page_total):
                page = doc.new_page(width=841.89, height=595.28)
                page.insert_text((765, 28), f'Page {idx + 1} of {page_total}', fontsize=9)
                page.insert_text((72, 72), f'{day_label} p.{idx + 1}')
            doc.save(str(output))
            doc.close()

        results = []
        with patch.object(batch, 'convert_pdf', side_effect=fake_convert_pdf):
            batch.run_batch(
                self.base,
                jobs,
                lambda job, path, notify: batch.build(job, path, {}, self.history, notify, None),
                lambda _: None,
                lambda job, path, issue: results.append((job, path, issue)),
            )

        self.assertEqual(len(results), 5)
        self.assertTrue(all(not issue for _, _, issue in results))
        # Individual daily PDFs keep their own per-day Page X of Y numbering
        with fitz.open(str(self.base / '03. 작업감독일보' / '작업감독일보_20261201.pdf')) as daily_doc:
            self.assertIn('Page 1 of 2', daily_doc[0].get_text())
            self.assertIn('Page 2 of 2', daily_doc[1].get_text())
        merged_path = self.base / '03. 작업감독일보' / '작업감독일보_통합_20261130_20261231.pdf'
        self.assertTrue(merged_path.is_file())
        with fitz.open(str(merged_path)) as doc:
            # 2026-11-30 (1p) + 2026-12-01 (2p) + 2026-12-02 (1p) + 2026-12-31 (1p) = 5 pages
            self.assertEqual(doc.page_count, 5)
            for page_no, page in enumerate(doc, start=1):
                txt = page.get_text()
                self.assertIn(f'Page {page_no} of 5', txt)
                self.assertNotIn('Page 1 of 1', txt)
                self.assertNotIn('Page 1 of 2', txt)
                self.assertNotIn('Page 2 of 2', txt)
            self.assertEqual(
                doc.get_toc(),
                [
                    [1, '2026년 11월', 1],
                    [2, '2026-11-30', 1],
                    [1, '2026년 12월', 2],
                    [2, '2026-12-01', 2],
                    [2, '2026-12-02', 4],
                    [2, '2026-12-31', 5],
                ],
            )
            self.assertIn('2026-11-30', doc[0].get_text())
            self.assertIn('2026-12-01', doc[1].get_text())
            self.assertIn('p.2', doc[2].get_text())
            self.assertIn('2026-12-31', doc[4].get_text())

    def test_cumulative_daily_merged_pdf_refuses_incomplete_binder_when_a_day_fails(self):
        import fitz

        jobs = list(batch.plan(
            '2026-12', self.history, {'daily': ('pdf',)}, daily_scope='cumulative'
        ))
        call_count = 0

        def flaky_convert_pdf(source, output):
            nonlocal call_count
            call_count += 1
            if call_count == 2:
                raise RuntimeError('transient Excel PDF failure')
            doc = fitz.open()
            doc.new_page()
            doc.save(str(output))
            doc.close()

        results = []
        with patch.object(batch, 'convert_pdf', side_effect=flaky_convert_pdf):
            batch.run_batch(
                self.base,
                jobs,
                lambda job, path, notify: openpyxl.Workbook().save(path),
                lambda _: None,
                lambda job, path, issue: results.append((job, path, issue)),
            )

        merged_job, merged_path, merged_issue = results[-1]
        self.assertTrue(merged_job.merged)
        self.assertFalse(merged_path.exists())
        self.assertIn('2026-12-01', merged_issue)
        # Other individual days still succeeded and remain saved
        self.assertTrue((self.base / '03. 작업감독일보' / '작업감독일보_20261130.pdf').is_file())
        self.assertTrue((self.base / '03. 작업감독일보' / '작업감독일보_20261231.pdf').is_file())

    def test_open_batch_ui_daily_scope_selector_auto_enables_pdf(self):
        from tkinter import ttk
        from types import SimpleNamespace
        from site_apps.central.src.tk_startup import create_root
        from site_apps.central.src.views.batch_reports import open_batch

        root = create_root()
        root.withdraw()
        self.addCleanup(lambda: root.destroy() if root.winfo_exists() else None)
        app = SimpleNamespace(batch_window=None, batch_export_active=False)
        with patch('tkinter.Toplevel.grab_set'):
            win = open_batch(app, root, '2026-12')
        self.addCleanup(lambda: win.destroy() if win.winfo_exists() else None)
        root.update_idletasks()

        def find_widgets(parent, cls):
            found = []
            for child in parent.winfo_children():
                if isinstance(child, cls):
                    found.append(child)
                found.extend(find_widgets(child, cls))
            return found

        combos = find_widgets(win, ttk.Combobox)
        from datetime import date
        from tkcalendar import DateEntry
        year, period, scope_box = combos
        created = find_widgets(win, DateEntry)[0]
        buttons = {w.cget('text'): w for w in find_widgets(win, ttk.Button)}
        self.assertEqual((year.get(), period.get()), ('2026년', '12월'))
        buttons['월말'].invoke()
        buttons['▶'].invoke()
        self.assertEqual((year.get(), period.get()), ('2027년', '01월'))
        self.assertEqual(created.get_date(), date(2026, 12, 31))
        buttons['◀'].invoke()
        self.assertEqual((year.get(), period.get()), ('2026년', '12월'))
        year.set('2028년')
        period.current(1)
        buttons['월말'].invoke()
        self.assertEqual(created.get_date(), date(2028, 2, 29))
        buttons['오늘'].invoke()
        self.assertEqual(created.get_date(), date.today())
        self.assertEqual(scope_box.get(), batch.DAILY_SCOPES['month'])
        checks = find_widgets(win, ttk.Checkbutton)
        # Row 1..4 have (xlsx, pdf) = 8 checkbuttons; daily is row 3 -> indices 4 (xlsx), 5 (pdf)
        daily_pdf_check = checks[5]
        self.assertNotIn('selected', daily_pdf_check.state())

        scope_box.set(batch.DAILY_SCOPES['cumulative'])
        scope_box.event_generate('<<ComboboxSelected>>')
        root.update_idletasks()
        self.assertIn('selected', daily_pdf_check.state())
        win.destroy()
        root.update_idletasks()
