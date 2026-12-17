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
            self.assertAlmostEqual(header_margin, top_margin)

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
                self.assertAlmostEqual(page.page_margins.header, 0.4)
            finally:
                loaded.close()

    def test_photo_log_auto_height_fits_within_a4_even_at_full_scale(self):
        from types import SimpleNamespace
        from site_apps.central.src.reports.photo_log_manager import PhotoLogMixin

        dummy = SimpleNamespace(
            photo_margin_top_var=SimpleNamespace(get=lambda: "0.4"),
            photo_margin_bottom_var=SimpleNamespace(get=lambda: "0.4"),
        )
        for num_rows in (1, 2, 3):
            cell_h = PhotoLogMixin._photo_log_auto_row_height(dummy, num_rows, 20.0)
            unscaled_page_height = 100.0 + num_rows * (cell_h + 20.0)
            printable_a4_height = 842.0 - (0.4 + 0.4) * 72.0
            self.assertLessEqual(unscaled_page_height, printable_a4_height)


if __name__ == "__main__":
    unittest.main()
