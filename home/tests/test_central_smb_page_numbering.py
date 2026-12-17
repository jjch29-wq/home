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

    def test_photo_log_auto_height_fills_a4_and_uses_page_fit_lock(self):
        from types import SimpleNamespace
        from site_apps.central.src.reports.photo_log_manager import PhotoLogMixin

        dummy = SimpleNamespace(
            photo_margin_top_var=SimpleNamespace(get=lambda: "0.4"),
            photo_margin_bottom_var=SimpleNamespace(get=lambda: "0.4"),
        )
        cell_h = PhotoLogMixin._photo_log_auto_row_height(dummy, 2, 20.0)
        self.assertAlmostEqual(cell_h, 352.2, places=1)

    def test_update_report_page_total_preserves_footer_logo_vml(self):
        from zipfile import ZipFile

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "report_with_footer.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["Page", 1, "of", 1])
            ws.oddFooter.right.text = "&G"
            wb.save(path)
            wb.close()

            # Inject a minimal Excel legacyDrawingHF (VML footer image) into the workbook zip.
            vml_bytes = (
                b'<xml xmlns:v="urn:schemas-microsoft-com:vml" '
                b'xmlns:o="urn:schemas-microsoft-com:office:office">'
                b'<v:shape id="RF"><v:imagedata o:relid="rId1"/></v:shape></xml>'
            )
            vml_rels_bytes = (
                b'<?xml version="1.0" encoding="UTF-8"?>'
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                b'<Relationship Id="rId1" '
                b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                b'Target="../media/footer_logo.jpeg"/></Relationships>'
            )
            sheet_rels_bytes = (
                b'<?xml version="1.0" encoding="UTF-8"?>'
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                b'<Relationship Id="rId99" '
                b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" '
                b'Target="../drawings/vmlDrawing1.vml"/></Relationships>'
            )
            patched = Path(folder) / "patched.xlsx"
            with ZipFile(path) as zin, ZipFile(patched, "w") as zout:
                for info in zin.infolist():
                    data = zin.read(info)
                    if info.filename == "xl/worksheets/sheet1.xml":
                        text = data.decode("utf-8").replace(
                            "</worksheet>",
                            '<legacyDrawingHF xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId99"/></worksheet>',
                        )
                        data = text.encode("utf-8")
                    elif info.filename == "[Content_Types].xml":
                        text = data.decode("utf-8").replace(
                            "</Types>",
                            '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
                            '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>',
                        )
                        data = text.encode("utf-8")
                    zout.writestr(info, data)
                zout.writestr("xl/drawings/vmlDrawing1.vml", vml_bytes)
                zout.writestr("xl/drawings/_rels/vmlDrawing1.vml.rels", vml_rels_bytes)
                zout.writestr("xl/media/footer_logo.jpeg", b"\xff\xd8\xff\xd9")
                zout.writestr("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels_bytes)

            self.assertEqual(update_report_page_total(patched, 3), 1)

            with ZipFile(patched) as zcheck:
                names = set(zcheck.namelist())
                self.assertIn("xl/drawings/ndtFooter1.vml", names)
                self.assertIn("xl/media/ndtFooter1_1.jpeg", names)
                self.assertIn("legacyDrawingHF", zcheck.read("xl/worksheets/sheet1.xml").decode("utf-8"))

            reloaded = openpyxl.load_workbook(patched, data_only=True)
            try:
                self.assertEqual([reloaded.active.cell(1, c).value for c in range(1, 5)], ["Page", 1, "of", 3])
            finally:
                reloaded.close()


if __name__ == "__main__":
    unittest.main()
