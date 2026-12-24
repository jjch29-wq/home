from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import openpyxl
import pandas as pd

from unittest.mock import patch

from site_apps.central.src.reports.report_extraction_mixin import (
    _pandas_excel_source,
    resolve_relocated_cloud_path,
)


class PMILegacyExcelTests(unittest.TestCase):
    def test_relocated_google_drive_letter_is_remapped_automatically(self):
        old_path = "F:/내 드라이브/01_업무_및_회사/보고서/PMI/260915/XL2-200983.xls"
        expected = r"G:\내 드라이브\01_업무_및_회사\보고서\PMI\260915\XL2-200983.xls"

        with patch(
            "site_apps.central.src.reports.report_extraction_mixin._safe_isfile",
            side_effect=lambda p: p == expected,
        ):
            self.assertEqual(resolve_relocated_cloud_path(old_path), expected)

    def test_missing_file_raises_file_not_found_instead_of_lock_error(self):
        with self.assertRaises(FileNotFoundError):
            with _pandas_excel_source("C:/nonexistent_dir_12345/missing.xls"):
                pass

    def test_ooxml_file_with_xls_suffix_is_readable(self):
        with TemporaryDirectory() as directory:
            xlsx = Path(directory, 'instrument.xlsx')
            legacy_name = Path(directory, 'XL2-200983.xls')
            workbook = openpyxl.Workbook()
            worksheet = workbook.active
            worksheet.append(['Cr', 'Ni', 'Mo'])
            worksheet.append([18.2, 8.1, 0.3])
            workbook.save(xlsx)
            xlsx.replace(legacy_name)

            with _pandas_excel_source(legacy_name) as readable:
                self.assertEqual(Path(readable).suffix, '.xlsx')
                frame = pd.read_excel(readable)

            self.assertEqual(frame.columns.tolist(), ['Cr', 'Ni', 'Mo'])
            self.assertEqual(frame.iloc[0].tolist(), [18.2, 8.1, 0.3])

    def test_tsv_file_with_xls_suffix_is_converted_and_readable(self):
        with TemporaryDirectory() as directory:
            legacy_name = Path(directory, 'XL2-200983.xls')
            legacy_name.write_text('Reading No\tCr\tNi\tMo\n1\t17.15\t10.42\t2.08\n', encoding='utf-8')

            with _pandas_excel_source(legacy_name) as readable:
                self.assertEqual(Path(readable).suffix, '.xlsx')
                frame = pd.read_excel(readable)

            self.assertEqual(frame.columns.tolist(), ['Reading No', 'Cr', 'Ni', 'Mo'])
            self.assertEqual(float(frame.iloc[0]['Cr']), 17.15)


if __name__ == '__main__':
    unittest.main()

