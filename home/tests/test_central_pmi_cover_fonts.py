import unittest

from openpyxl import Workbook
from openpyxl.styles import Font

from site_apps.central.src.reports.ndt_report_runners import normalize_pmi_cover_fonts


class PmiCoverFontTests(unittest.TestCase):
    def test_standard_cover_labels_and_values_use_nine_point(self):
        ws = Workbook().active
        ws["A11"].value = "Project 공사명"
        ws["E11"].value = "25-F-K지역 시설공사"
        ws["E13"].value = "COLUMN,BRACKET"
        ws["E17"].value = "SM355A"
        for ref in ("A11", "E11", "E13", "E17"):
            ws[ref].font = Font(name="Arial", size=5, bold=True)

        normalize_pmi_cover_fonts(ws)

        for ref in ("A11", "E11", "E13", "E17"):
            self.assertEqual(ws[ref].font.sz, 9)
            self.assertTrue(ws[ref].font.bold)

    def test_long_equipment_description_shrinks_but_result_stays_nine_point(self):
        ws = Workbook().active
        ws["E19"].value = "Alloy Analyzer 합금분석기 (XRF) / NITON XL2 100G (Serial No:X-ray)"
        ws["E21"].value = "SEE TO ATTACHMENT OF RESULTS"

        normalize_pmi_cover_fonts(ws)

        self.assertEqual(ws["E19"].font.sz, 8)
        self.assertTrue(ws["E19"].alignment.shrink_to_fit)
        self.assertEqual(ws["E21"].font.sz, 9)


if __name__ == "__main__":
    unittest.main()
