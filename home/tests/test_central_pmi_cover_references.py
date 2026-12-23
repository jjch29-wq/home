import unittest

from openpyxl import Workbook

from site_apps.central.src.reports.ndt_report_runners import (
    apply_pmi_cover_reference_fields,
    apply_pmi_eulji_right_columns_header,
    extract_pmi_test_venue,
    format_pmi_ditto_column,
    format_pmi_short_date,
    get_pmi_element_value,
    merge_pmi_examiner_signature,
    normalize_pmi_cover_fonts,
    resolve_pmi_print_elements,
    resolve_pmi_result_header_label,
)


class PmiCoverReferenceTests(unittest.TestCase):
    def test_project_name_is_not_prefixed_with_hardcoded_contract_by_default(self):
        ws = Workbook().active
        ws.merge_cells("A13:D13")
        ws.merge_cells("A14:D14")
        ws.merge_cells("A15:D15")
        ws.merge_cells("A16:D16")
        ws.merge_cells("K11:M11")
        ws.merge_cells("K12:M12")
        ws["A13"] = "Item Name / No."
        ws["A14"] = "제품명 / 제품번호"
        ws["A15"] = "Item Size"
        ws["A16"] = "제품크기"
        ws["K11"] = "Doc. No./Dwg. No."
        ws["K12"] = "계약 번호 / 도면 번호"
        ws["N11"] = "N/A"
        ws["N17"] = "ASME / SIS"
        ws["K18"] = "절차서"

        apply_pmi_cover_reference_fields(
            ws,
            "ASTM A312 TP316L",
            "Project PROVIDENCE",
            "PIPE",
        )

        self.assertEqual(ws["E11"].value, "Project PROVIDENCE")
        self.assertEqual(ws["A13"].value, "Item Name / No.\n제품명 / 제품번호")
        self.assertIsNone(ws["A14"].value)
        self.assertEqual(ws["E13"].value, 'PIPE\n제품번호 "을지" 참조')
        self.assertEqual(ws["A15"].value, "Item Size\n제품크기")
        self.assertIsNone(ws["A16"].value)
        self.assertEqual(ws["E15"].value, "N/A")
        self.assertEqual(ws["K11"].value, "Doc. No./Dwg. No.\n계약 번호 / 도면 번호")
        self.assertIsNone(ws["K12"].value)
        self.assertEqual(ws["N11"].value, '도면번호 "을지" 참조')
        self.assertEqual(ws["N15"].value, "1.25Cr 0.5Mo")
        self.assertEqual(ws["K17"].value, "Specification\n적용 규격")
        merged_ranges = {str(cell_range) for cell_range in ws.merged_cells.ranges}
        self.assertIn("A13:D14", merged_ranges)
        self.assertIn("A15:D16", merged_ranges)
        self.assertIn("K11:M12", merged_ranges)
        self.assertIn("K17:M18", merged_ranges)
        self.assertEqual(ws["N17"].value, "ASTM A312 TP316L")
        self.assertEqual(
            ws["E19"].value,
            "Alloy Analyzer 합금분석기 (XRF) / NITON XL2 100G (Serial No:200983)",
        )
        self.assertEqual(ws["E21"].value, '"을지" 참조')
        self.assertEqual(ws["A23"].value, "Remarks")
        self.assertIn("A23:D23", merged_ranges)
        self.assertEqual(ws["A23"].font.sz, 12)

    def test_existing_custom_equipment_and_test_block_are_preserved(self):
        ws = Workbook().active
        ws["N15"] = "SS316 Reference Block"
        ws["E19"] = "Portable OES Spectrometer / PMI-MASTER Smart"

        apply_pmi_cover_reference_fields(
            ws,
            "KS D 3515 SM355A",
            "25-F-K지역 시설공사",
            "BEAM",
            contract_title="2026년 비파괴검사 연간단가",
        )

        self.assertEqual(ws["E11"].value, "2026년 비파괴검사 연간단가\n25-F-K지역 시설공사")
        self.assertEqual(ws["N15"].value, "SS316 Reference Block")
        self.assertEqual(ws["E19"].value, "Portable OES Spectrometer / PMI-MASTER Smart")

    def test_examiner_blocks_are_combined(self):
        ws = Workbook().active
        ws.merge_cells("A42:D44")
        ws.merge_cells("E42:G44")
        ws.merge_cells("H42:J44")
        ws["A42"] = "Examined by :"
        ws["E42"] = "JIN CHEOL, JU"
        ws["A47"] = "검 사 자 :"
        ws["E47"] = "주 진 철"

        merge_pmi_examiner_signature(ws)

        self.assertEqual(ws["A44"].value, "Examined by / 검사자\n\nJIN CHEOL, JU / 주진철")
        self.assertEqual(ws["G44"].value, "서명\n\nSignature")
        self.assertEqual(ws["A44"].alignment.horizontal, "center")
        self.assertEqual(ws["A44"].font.sz, 10)
        merged_ranges = {str(cell_range) for cell_range in ws.merged_cells.ranges}
        self.assertEqual(merged_ranges, {"A44:F47", "G44:J47"})
        self.assertEqual(ws["J42"].border.right.style, "thin")
        self.assertEqual(ws["K42"].border.left.style, "thin")
        self.assertIsNone(ws["D45"].border.bottom.style)

    def test_pmi_print_elements_and_ditto_helpers(self):
        mapped = resolve_pmi_print_elements(
            configured_elements=["Cr", "Mo", "-", "Mn", "-"],
            column_keys=["No", "Ni", "Cr", "Mo", "Mn"],
        )
        self.assertEqual(mapped, [("Cr", 8), ("Mo", 9), ("Mn", 11)])
        row = {"Ni": 0.25, "Cr": 0.10, "Mo": 0.08, "Mn": 1.24}
        self.assertEqual(get_pmi_element_value(row, "MN"), 1.24)

        ws = Workbook().active
        ws.merge_cells("O11:O18")
        ws.merge_cells("P11:S18")
        ws.merge_cells("T11:T18")
        apply_pmi_eulji_right_columns_header(ws)
        self.assertEqual(ws["O11"].value, "Date\n검사일")
        self.assertEqual(ws["P11"].value, "Test\nVenue\n검사장소")
        self.assertEqual(format_pmi_short_date("2026-12-21"), "26.12.21")
        self.assertEqual(
            format_pmi_ditto_column(["26.12.21", "26.12.21", "26.12.21", "26.12.21"]),
            ["26.12.21", '"', '"', "26.12.21"],
        )
        self.assertEqual(
            resolve_pmi_result_header_label([{"Grade": "MATCH"}, {"Grade": "NG (LOW Mn)"}]),
            "PARTIAL\nNG",
        )

    def test_multiline_project_name_and_eulji_venue_extraction(self):
        ws = Workbook().active
        apply_pmi_cover_reference_fields(
            ws,
            "KS D 3515 SM355A",
            "2026년 비파괴검사 연간단가\n25-F-K지역 시설공사",
            "BEAM",
            contract_title="2026년 비파괴검사 연간단가",
        )
        normalize_pmi_cover_fonts(ws)
        self.assertEqual(ws["E11"].value, "2026년 비파괴검사 연간단가\n25-F-K지역 시설공사")
        self.assertTrue(ws["E11"].alignment.wrap_text)
        self.assertTrue(ws["N5"].alignment.wrap_text)
        self.assertTrue(ws["E17"].alignment.wrap_text)
        self.assertEqual(
            extract_pmi_test_venue("2026년 비파괴검사 연간단가\n25-F-K지역 시설공사"),
            "25-F-K지역 시설공사",
        )
        self.assertEqual(extract_pmi_test_venue("Project PROVIDENCE"), "Project PROVIDENCE")


if __name__ == "__main__":
    unittest.main()

