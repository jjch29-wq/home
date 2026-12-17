from pathlib import Path
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.reports.photo_log_manager import build_photo_log_page_header
from site_apps.central.src.services.smb_template_filler import update_report_page_total


class SmbPageNumberingTests(unittest.TestCase):
    def test_existing_report_total_includes_separate_photo_pages(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "report.xlsx"
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.append(["Page", 1, "of", 1])
            workbook.save(path)
            workbook.close()

            self.assertEqual(update_report_page_total(path, 3), 1)

            updated = openpyxl.load_workbook(path, data_only=True)
            try:
                self.assertEqual(
                    [updated.active.cell(1, column).value for column in range(1, 5)],
                    ["Page", 1, "of", 3],
                )
            finally:
                updated.close()

    def test_photo_log_header_stays_above_top_table_margin_without_newlines(self):
        import xlsxwriter

        for top_margin in (0.4, 0.5, 0.75):
            header_text, header_margin = build_photo_log_page_header(top_margin, "3")
            self.assertNotIn("\n", header_text)
            self.assertIn("Page   &P   of   3", header_text)
            self.assertLessEqual(header_margin, top_margin - 0.22)

        with tempfile.TemporaryDirectory() as folder:
            out_path = Path(folder) / "photo.xlsx"
            wb = xlsxwriter.Workbook(str(out_path))
            ws = wb.add_worksheet("사진대장")
            ws.set_margins(left=0.4, right=0.4, top=0.4, bottom=0.4)
            header_text, header_margin = build_photo_log_page_header(0.4, "3")
            ws.set_header(header_text, {"margin": header_margin})
            wb.close()

            loaded = openpyxl.load_workbook(out_path)
            try:
                page = loaded["사진대장"]
                self.assertNotIn("\n", page.oddHeader.right.text)
                self.assertAlmostEqual(page.page_margins.top, 0.4)
                self.assertAlmostEqual(page.page_margins.header, 0.17)
            finally:
                loaded.close()


if __name__ == "__main__":
    unittest.main()
