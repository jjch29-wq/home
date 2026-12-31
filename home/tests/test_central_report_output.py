from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services import report_output
from site_apps.central.src.section_line_billing_dialog import SectionLineBillingDialog
from site_apps.central.src.services.report_output import publish

def claim(path, notify):
    item = dict(cat='RT', spec='100A', method='RT', unit='매', work_time='주간', price=1000)
    for key in ('c', 'cur', 'tot', 'p', 'rem'):
        qty = int(key in ('c', 'cur', 'tot'))
        item[key+'_qty'] = qty
        item[key+'_amt'] = qty * 1000
    row = dict(date='2026-12-01', line='A1', sec='Sec.01', method='RT', shift='주간', size='100A',
               unit='매', qty=1, joint='S01', res='합격', is_re_excluded=False)
    snapshot = (dict(bill_items=[item], line_records=[row]), '1', 'Sec.01', '')
    SectionLineBillingDialog._write_workbook(path, snapshot, notify)


class ReportOutputTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.target = Path(temp.name) / '청구서.xlsx'
        self.target.write_bytes(b'original')
        self.steps = []

    def test_excel_keeps_sheets_and_amounts(self):
        publish(self.target, claim, self.steps.append)
        wb = openpyxl.load_workbook(self.target)
        self.addCleanup(wb.close)
        self.assertEqual(len(wb.worksheets), 4)
        self.assertEqual(wb.worksheets[-1]['M5'].value, 1100)
        self.assertEqual(self.steps[-1], '파일 저장')

    def test_failed_conversion_keeps_previous_file(self):
        target = self.target.with_suffix('.PDF')
        target.write_bytes(b'old pdf')
        with patch.object(report_output, 'convert_pdf', side_effect=RuntimeError('Excel unavailable')):
            with self.assertRaises(RuntimeError):
                publish(target, claim, self.steps.append, pdf=True)
        self.assertEqual(self.steps[-1], 'PDF 변환')
        self.assertEqual(target.read_bytes(), b'old pdf')
        self.assertEqual(set(target.parent.iterdir()), {self.target, target})

    def test_locked_file_shows_actionable_message(self):
        with patch.object(report_output.os, 'replace', side_effect=PermissionError('locked')):
            with self.assertRaises(PermissionError) as caught:
                publish(self.target, claim, self.steps.append)
        self.assertEqual(self.target.read_bytes(), b'original')
        message = report_output.error_detail(caught.exception, self.steps[-1], self.target)
        for text in ('닫고', '파일 저장', str(self.target), 'locked'):
            self.assertIn(text, message)

    def test_empty_output_is_not_published(self):
        with self.assertRaises(ValueError):
            publish(self.target, lambda path, notify: Path(path).touch(), self.steps.append)
        self.assertEqual(self.target.read_bytes(), b'original')
