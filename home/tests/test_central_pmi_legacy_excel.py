from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import openpyxl
import pandas as pd

from site_apps.central.src.reports.report_extraction_mixin import _pandas_excel_source


class PMILegacyExcelTests(unittest.TestCase):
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


if __name__ == '__main__':
    unittest.main()
