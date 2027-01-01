import unittest

from openpyxl import Workbook

from site_apps.central.src.reports.report_sheet_styler import ReportSheetStylerMixin
from site_apps.central.src.reports.ndt_report_app import apply_pmi_standard_print_config


class Harness(ReportSheetStylerMixin):
    def __init__(self):
        self.current_mode = "PMI"
        self.config = {
            "GAPJI_PRINT_END_ROW": 51,
            "PRINT_END_ROW": 46,
            "PMI_PRINT_END_ROW": 46,
        }


class PMIPrintAlignmentTests(unittest.TestCase):
    def test_legacy_saved_values_are_migrated_to_company_standard(self):
        config = {
            'PMI_PRINT_END_ROW': '47',
            'CUSTOM_ROW_HEIGHT_PMI_DATA': 19.5,
            'MARGIN_PMI_DATA_LEFT': 0.5,
        }

        apply_pmi_standard_print_config(config)

        self.assertEqual(config['PMI_PRINT_END_ROW'], 46)
        self.assertEqual(config['PRINT_END_ROW'], 46)
        self.assertEqual(config['CUSTOM_ROW_HEIGHT_PMI_DATA'], 21.2)
        self.assertEqual(config['MARGIN_PMI_DATA_LEFT'], 0.40)
        self.assertEqual(config['MARGIN_PMI_DATA_TOP'], 0.82)
        self.assertEqual(config['PRINT_AREA_PMI_DATA'], 'A1:T46')

    def test_cover_and_data_share_top_anchor_and_margins(self):
        workbook = Workbook()
        cover = workbook.active
        data = workbook.create_sheet()
        harness = Harness()

        harness.force_print_settings(cover, context="COVER")
        harness.force_print_settings(data, context="DATA")

        for sheet in (cover, data):
            self.assertFalse(sheet.print_options.verticalCentered)
            self.assertTrue(sheet.print_options.horizontalCentered)
            self.assertEqual(sheet.page_margins.left, 0.40)
            self.assertEqual(sheet.page_margins.right, 0.40)
            self.assertEqual(sheet.page_margins.top, 0.82)
            self.assertEqual(sheet.page_margins.bottom, 0.25)

    def test_final_company_layout_overrides_legacy_profile_values(self):
        workbook = Workbook()
        cover = workbook.active
        data = workbook.create_sheet()
        harness = Harness()

        data.print_area = 'A1:T47'
        for row in range(19, 46):
            data.row_dimensions[row].height = 19.5
        data.print_options.verticalCentered = True

        cover.column_dimensions['I'].width = 13
        data.column_dimensions['I'].width = 4.83
        cover_width = harness._pmi_print_width(cover)
        data_width = harness._pmi_print_width(data)

        harness.enforce_pmi_standard_print_layout(cover, is_cover=True, cover_width=cover_width)
        harness.enforce_pmi_standard_print_layout(data, is_cover=False, cover_width=cover_width)

        self.assertEqual(str(cover.print_area), "'Sheet'!$A$1:$T$51")
        self.assertEqual(str(data.print_area), "'Sheet1'!$A$1:$T$46")
        self.assertEqual(cover.page_setup.fitToWidth, 1)
        self.assertEqual(cover.page_setup.fitToHeight, 0)
        self.assertEqual(data.page_setup.fitToWidth, 1)
        self.assertEqual(data.page_setup.fitToHeight, 0)
        data_heights = {data.row_dimensions[row].height for row in range(19, 46)}
        self.assertEqual(len(data_heights), 1)
        row_h = next(iter(data_heights))
        self.assertGreaterEqual(row_h, 16.0)
        self.assertLessEqual(row_h, 32.0)
        self.assertEqual(
            data.row_dimensions[46].height,
            round(10.0 * data_width / cover_width, 2),
        )
        self.assertFalse(data.print_options.verticalCentered)

    def test_cover_width_matches_data_without_squeezing_detail_columns(self):
        workbook = Workbook()
        cover = workbook.active
        data = workbook.create_sheet()
        harness = Harness()
        cover.column_dimensions['I'].width = 13
        cover.column_dimensions['J'].width = 13
        data.column_dimensions['I'].width = 4.83
        data.column_dimensions['J'].width = 4.61

        original_detail_widths = {
            column: cover.column_dimensions[column].width
            for column in ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H')
        }
        harness.fit_pmi_cover_width_preserving_details(cover, data)

        for column, width in original_detail_widths.items():
            self.assertGreaterEqual(cover.column_dimensions[column].width, width)
        label_width = sum(cover.column_dimensions[column].width for column in ('K', 'L', 'M'))
        left_value_width = sum(cover.column_dimensions[column].width for column in ('E', 'F', 'G', 'H', 'I', 'J'))
        value_width = sum(cover.column_dimensions[column].width for column in ('N', 'O', 'P', 'Q', 'R', 'S', 'T'))
        total = harness._pmi_print_width(cover)
        self.assertLess(label_width, value_width)
        self.assertAlmostEqual(label_width / total, 0.17, places=2)
        self.assertLessEqual(left_value_width / total, 0.36)
        self.assertGreaterEqual(value_width / total, 0.26)
        self.assertAlmostEqual(
            total,
            harness._pmi_print_width(data),
            places=3,
        )

    def test_pmi_footer_tracks_bottom_of_report_box_and_aligns_with_margins(self):
        workbook = Workbook()
        workbook._fonts[0].name = "돋움"
        cover = workbook.active
        data = workbook.create_sheet()
        harness = Harness()

        # Simulate user's Korean Dotum 11pt PMI cover (~86.67 width, ~738.5pt content height)
        for sheet in (cover, data):
            for col in range(1, 21):
                sheet.column_dimensions[chr(64 + col)].width = 86.67 / 20.0
        for row in range(1, 51):
            cover.row_dimensions[row].height = 738.5 / 50.0
        for row in range(1, 19):
            data.row_dimensions[row].height = (750.0 - 27 * 21.2) / 18.0

        harness.enforce_pmi_standard_print_layout(cover, is_cover=True, cover_width=86.67)
        harness.enforce_pmi_standard_print_layout(data, is_cover=False, cover_width=86.67)

        for sheet in (cover, data):
            self.assertTrue(sheet.HeaderFooter.alignWithMargins)
            # Footer sits ~3 mm below the 240 mm report box without overlapping
            self.assertGreaterEqual(sheet.page_margins.footer, 0.25)
            self.assertLessEqual(sheet.page_margins.footer, 1.05)

        # Shorter cover box raises the footer further so it stays right under the table
        for row in range(1, 51):
            cover.row_dimensions[row].height = 680.0 / 50.0
        shorter_footer = harness._compute_pmi_footer_margin(cover, is_cover=True)
        self.assertGreater(shorter_footer, cover.page_margins.footer)

        # Very tall content clamps cleanly to >= 0.15 in without overlapping the box
        for row in range(1, 51):
            cover.row_dimensions[row].height = 25.0
        self.assertEqual(harness._compute_pmi_footer_margin(cover, is_cover=True), 0.15)

    def test_stale_office_pc_custom_dimensions_cannot_override_pmi_layout(self):
        config = {
            'CUSTOM_ROWS_PMI_COVER': '1-50',
            'CUSTOM_ROW_HEIGHT_PMI_COVER': 12.0,
            'CUSTOM_COLS_PMI_COVER': 'A-T',
            'CUSTOM_COL_WIDTH_PMI_COVER': 5.0,
            'CUSTOM_COLS_PMI_DATA': 'A-T',
            'CUSTOM_COL_WIDTH_PMI_DATA': 4.0,
            'CUSTOM_ROWS_COVER': '1-50',
            'CUSTOM_COLS_COVER': 'A-T',
        }
        apply_pmi_standard_print_config(config)

        self.assertEqual(config['CUSTOM_ROWS_PMI_COVER'], '')
        self.assertEqual(config['CUSTOM_COLS_PMI_COVER'], '')
        self.assertEqual(config['CUSTOM_COLS_PMI_DATA'], '')

        workbook = Workbook()
        cover = workbook.active
        cover.column_dimensions['A'].width = 6.5
        cover.row_dimensions[11].height = 18.0

        harness = Harness()
        harness.config = config
        harness.apply_custom_dimensions(cover, 'COVER')

        self.assertEqual(cover.column_dimensions['A'].width, 6.5)
        self.assertEqual(cover.row_dimensions[11].height, 18.0)

    def test_plant_triple_data_sheet_uses_13_columns_and_240mm_box(self):
        workbook = Workbook()
        workbook._fonts[0].name = "돋움"
        cover = workbook.active
        data = workbook.create_sheet("PMI(을)")
        harness = Harness()

        triple_widths = {
            'A': 4.5, 'B': 4.5, 'C': 3.0, 'D': 3.0, 'E': 5.5, 'F': 7.0,
            'G': 8.5, 'H': 6.5, 'I': 7.5, 'J': 7.5, 'K': 7.5, 'L': 7.5, 'M': 19.2,
        }
        for col, w in triple_widths.items():
            data.column_dimensions[col].width = w
        for col in ('N', 'O', 'P', 'Q', 'R', 'S', 'T'):
            data.column_dimensions[col].width = 0
            data.column_dimensions[col].hidden = True
        for r in range(1, 5):
            data.row_dimensions[r].height = 15.5
        for r in range(5, 19):
            data.row_dimensions[r].height = 14.8

        cover_width = harness._pmi_print_width(cover, max_col=20)
        harness.enforce_pmi_standard_print_layout(
            data, is_cover=False, cover_width=cover_width, is_triple=True
        )

        self.assertEqual(str(data.print_area), "'PMI(을)'!$A$1:$M$46")
        self.assertAlmostEqual(harness._pmi_print_width(data, max_col=13), 91.7, places=1)
        scale = harness._compute_pmi_print_scale(data, max_col=13)
        box_pt = sum(data.row_dimensions[r].height for r in range(5, 46))
        box_mm = (box_pt * scale / 72.0) * 25.4
        self.assertAlmostEqual(box_mm, 240.0, delta=1.5)
        self.assertGreaterEqual(data.page_margins.footer, 0.25)
        self.assertLessEqual(data.page_margins.footer, 0.55)

    def test_standard_20_col_data_sheet_reaches_240mm_box_without_24pt_clamp(self):
        workbook = Workbook()
        workbook._fonts[0].name = "돋움"
        cover = workbook.active
        data = workbook.create_sheet("을")
        harness = Harness()

        for col in range(1, 21):
            letter = chr(64 + col)
            cover.column_dimensions[letter].width = 113.47 / 20.0
            data.column_dimensions[letter].width = 113.47 / 20.0
        for r in range(1, 5):
            data.row_dimensions[r].height = 17.5
        for r in range(5, 19):
            data.row_dimensions[r].height = 244.0 / 14.0

        harness.enforce_pmi_standard_print_layout(
            data, is_cover=False, cover_width=113.47, is_triple=False
        )

        scale = harness._compute_pmi_print_scale(data, max_col=20)
        box_pt = sum(data.row_dimensions[r].height for r in range(5, 46))
        box_mm = (box_pt * scale / 72.0) * 25.4
        self.assertGreater(data.row_dimensions[19].height, 24.0)
        self.assertAlmostEqual(box_mm, 240.0, delta=1.5)
        self.assertGreaterEqual(data.page_margins.footer, 0.35)
        self.assertLessEqual(data.page_margins.footer, 0.70)

    def test_plant_triple_cover_uses_balanced_pmi_frame_and_240mm_box(self):
        workbook = Workbook()
        workbook._fonts[0].name = "돋움"
        cover = workbook.active
        data = workbook.create_sheet("PMI(을)")
        harness = Harness()

        # Simulate unbalanced PLANT_TRIPLE raw cover (narrow A:D ~10%, wide K:M ~31%)
        for col in range(1, 5):
            cover.column_dimensions[chr(64 + col)].width = 3.0
        for col in range(5, 11):
            cover.column_dimensions[chr(64 + col)].width = 6.5
        for col in range(11, 14):
            cover.column_dimensions[chr(64 + col)].width = 12.5
        for col in range(14, 21):
            cover.column_dimensions[chr(64 + col)].width = 5.0
        for r in range(1, 51):
            cover.row_dimensions[r].height = 15.0
        cover['A23'] = 'Remarks'
        cover['C24'] = 'Acceptance Criteria(%) : SM355A'

        harness.fit_pmi_cover_width_preserving_details(cover, data, target_width_override=90.0)
        harness.enforce_pmi_standard_print_layout(cover, is_cover=True, cover_width=90.0, is_triple=True)

        total = harness._pmi_print_width(cover, max_col=20)
        ad_w = sum(cover.column_dimensions[chr(64 + c)].width for c in range(1, 5))
        km_w = sum(cover.column_dimensions[chr(64 + c)].width for c in range(11, 14))
        self.assertAlmostEqual(total, 90.0, places=1)
        self.assertAlmostEqual(ad_w / total, 0.18, places=2)
        self.assertAlmostEqual(km_w / total, 0.17, places=2)
        scale = harness._compute_pmi_print_scale(cover, max_col=20)
        self.assertGreaterEqual(scale, 0.80)
        box_pt = sum(cover.row_dimensions[r].height for r in range(5, 51))
        box_mm = (box_pt * scale / 72.0) * 25.4
        self.assertAlmostEqual(box_mm, 240.0, delta=1.5)
        self.assertGreaterEqual(cover.page_margins.footer, 0.30)
        self.assertLessEqual(cover.page_margins.footer, 0.60)


if __name__ == "__main__":
    unittest.main()
