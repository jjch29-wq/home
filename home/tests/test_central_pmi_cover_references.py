import unittest

from openpyxl import Workbook

from site_apps.central.src.reports.ndt_report_runners import (
    apply_pmi_cover_reference_fields,
    apply_pmi_eulji_right_columns_header,
    format_pmi_ditto_column,
    format_pmi_short_date,
    get_pmi_element_value,
    merge_pmi_examiner_signature,
    resolve_pmi_print_elements,
    resolve_pmi_result_header_label,
)


class PmiCoverReferenceTests(unittest.TestCase):
    def test_approved_reference_values_replace_procedure_block(self):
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
            "KS D 3515 SM355A",
            "25-F-K지역 시설공사",
            "Girder, Tie-bar, Beam",
        )

        self.assertEqual(
            ws["E11"].value,
            "2026년 비파괴검사 연간단가\n25-F-K지역 시설공사",
        )
        self.assertEqual(ws["A13"].value, "Item Name / No.\n제품명 / 제품번호")
        self.assertIsNone(ws["A14"].value)
        self.assertEqual(ws["E13"].value, 'Girder, Tie-bar, Beam\n제품번호 "을지" 참조')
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
        self.assertEqual(ws["K11"].alignment.vertical, "center")
        self.assertEqual(ws["K17"].alignment.vertical, "center")
        self.assertEqual(ws["N17"].value, "KS D 3515 SM355A")
        self.assertEqual(
            ws["E19"].value,
            "Alloy Analyzer 합금분석기 (XRF) / NITON XL2 100G (Serial No:200983)",
        )
        self.assertEqual(ws["E21"].value, '"을지" 참조')
        self.assertEqual(ws["A23"].value, "Remarks")
        self.assertIn("A23:D23", {str(cell_range) for cell_range in ws.merged_cells.ranges})
        self.assertEqual(ws["A23"].font.sz, 12)

    def test_remarks_heading_is_split_from_large_body_merge(self):
        ws = Workbook().active
        ws["A22"] = "Remarks"
        ws.merge_cells("A22:D23")

        apply_pmi_cover_reference_fields(ws, "SM355A")

        self.assertEqual(ws["A23"].value, "Remarks")
        self.assertEqual(ws["A23"].font.sz, 12)
        self.assertIn("A23:D23", {str(cell_range) for cell_range in ws.merged_cells.ranges})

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
        self.assertIsNone(ws["A47"].value)
        self.assertIsNone(ws["E47"].value)

    def test_reference_writer_accepts_non_anchor_merged_coordinates(self):
        ws = Workbook().active
        ws.merge_cells("M11:N11")
        ws.merge_cells("M15:N15")

        apply_pmi_cover_reference_fields(ws, "KS D 3515 SM355A", "현장", "BEAM")

        self.assertEqual(ws["M11"].value, '도면번호 "을지" 참조')
        self.assertEqual(ws["M15"].value, "1.25Cr 0.5Mo")
        self.assertEqual(ws["N17"].value, "KS D 3515 SM355A")

    def test_pmi_print_elements_follow_configured_header_slots(self):
        mapped = resolve_pmi_print_elements(
            configured_elements=["Mn", "-", "-", "-", "-"],
            column_keys=["No", "Ni", "Cr", "Mo", "Mn"],
        )
        self.assertEqual(mapped, [("Mn", 8)])

        mapped_multi = resolve_pmi_print_elements(
            configured_elements=["Cr", "Mo", "-", "Mn", "-"],
            column_keys=["No", "Ni", "Cr", "Mo", "Mn"],
        )
        self.assertEqual(mapped_multi, [("Cr", 8), ("Mo", 9), ("Mn", 11)])

        row = {"Ni": 0.25, "Cr": 0.10, "Mo": 0.08, "Mn": 1.24}
        self.assertEqual(get_pmi_element_value(row, "Mn"), 1.24)
        self.assertEqual(get_pmi_element_value(row, "MN"), 1.24)

    def test_pmi_eulji_right_columns_header_and_short_date(self):
        ws = Workbook().active
        ws.merge_cells("O11:O18")
        ws.merge_cells("P11:S18")
        ws.merge_cells("T11:T18")
        ws["O11"] = "Examiner\n검 사 자"
        ws["P11"] = "Date\n검사일"
        ws["T11"] = "Remark\n비   고"

        apply_pmi_eulji_right_columns_header(ws)

        self.assertEqual(ws["O11"].value, "Date\n검사일")
        self.assertEqual(ws["P11"].value, "Test\nVenue\n검사장소")
        self.assertEqual(ws["T11"].value, "Remark\n비   고")
        self.assertEqual(format_pmi_short_date("2026-12-21"), "26.12.21")
        self.assertEqual(format_pmi_short_date("2026.08.20"), "26.08.20")
        self.assertEqual(format_pmi_short_date("26.08.20"), "26.08.20")

    def test_pmi_result_header_label_reflects_ng_presence(self):
        self.assertEqual(
            resolve_pmi_result_header_label([{"Grade": "MATCH"}, {"Grade": "MATCH"}]),
            "ALL\nMATCH",
        )
        self.assertEqual(
            resolve_pmi_result_header_label([{"Grade": "MATCH"}, {"Grade": "NG (LOW Mn)"}]),
            "PARTIAL\nNG",
        )
        self.assertEqual(
            resolve_pmi_result_header_label([{"Grade": "NG (LOW Mn)"}]),
            "ALL\nNG",
        )

    def test_pmi_ditto_column_shows_first_and_last_actual_values(self):
        self.assertEqual(
            format_pmi_ditto_column(["26.12.21", "26.12.21", "26.12.21", "26.12.21"]),
            ["26.12.21", '"', '"', "26.12.21"],
        )
        self.assertEqual(
            format_pmi_ditto_column(["26.12.21", "26.12.21"]),
            ["26.12.21", "26.12.21"],
        )
        self.assertEqual(
            format_pmi_ditto_column(["26.12.21", "26.12.21", "26.12.21", "26.12.22", "26.12.22", "26.12.22"]),
            ["26.12.21", '"', "26.12.21", "26.12.22", '"', "26.12.22"],
        )
        self.assertEqual(
            format_pmi_ditto_column(["", "1회차", "1회차", "1회차", ""]),
            ["", "1회차", '"', "1회차", ""],
        )


if __name__ == "__main__":
    unittest.main()
