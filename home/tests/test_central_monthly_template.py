import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services import monthly_template as templates
from site_apps.central.src.services.monthly_report_manager import MonthlyReportManager


class MonthlyTemplateTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.path = self.folder / '월간 양식.xlsx'

    def test_last_successful_path_is_local_and_missing_files_are_ignored(self):
        self.path.touch()
        with patch.dict(os.environ, LOCALAPPDATA=str(self.folder)), \
                patch.object(Path, 'home', return_value=self.folder), \
                patch.object(templates, 'is_development', return_value=True):
            templates.remember_template(self.path)
            self.assertEqual(templates.last_template(), str(self.path))
            with patch.object(templates, 'is_development', return_value=False):
                self.assertEqual(templates.last_template(), '')
            self.path.unlink()
            self.assertEqual(templates.last_template(), '')

    def test_invalid_template_leaves_existing_output_untouched(self):
        history = self.folder / 'history.json'
        history.write_text('{"2026-10-01": {}}', encoding='utf-8')
        output = self.folder / 'report.xlsx'
        output.write_bytes(b'original')
        for damaged in (True, False):
            with self.subTest(damaged=damaged):
                if damaged:
                    self.path.write_bytes(b'broken')
                else:
                    openpyxl.Workbook().save(self.path)
                with self.assertRaisesRegex(ValueError, '양식을 열' if damaged else 'B382'):
                    MonthlyReportManager(self.path).generate_report(history, '2026-10', output)
                self.assertEqual(output.read_bytes(), b'original')

    def test_missing_last_detail_header_identifies_cell(self):
        template = Path(__file__).resolve().parents[2] / 'Test_MonthlyReport_2026-08.xlsx'
        sheet = openpyxl.load_workbook(template).active
        sheet['D497'] = None
        with self.assertRaisesRegex(ValueError, 'D497'):
            templates.validate_layout(sheet, MonthlyReportManager(template).table_markers)
