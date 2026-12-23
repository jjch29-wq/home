import unittest

import openpyxl

from site_apps.central.src.reports.report_extraction_mixin import ReportExtractionMixin


class Harness(ReportExtractionMixin):
    def __init__(self, limits):
        self._limits = limits

    def _collect_pmi_active_criteria(self):
        return [{
            'name': 'SM355A',
            'item': 'H-BEAM',
            'limits': self._limits,
            'spec_text': '',
        }]


class PMIAcceptanceLayoutTests(unittest.TestCase):
    def worksheet(self):
        worksheet = openpyxl.Workbook().active
        worksheet['A24'] = 'template marker'
        return worksheet

    def test_single_element_places_tolerance_immediately_below(self):
        worksheet = self.worksheet()

        Harness({'Mn': (0.90, 1.50)})._apply_pmi_acceptance_criteria(worksheet)

        self.assertEqual(worksheet['C24'].value, 'Acceptance Criteria(%) : SM355A')
        self.assertNotIn('H-BEAM', worksheet['C24'].value)
        self.assertEqual(worksheet['C26'].value, 'Manganese')
        self.assertEqual(worksheet['F26'].value, '0.90% 이상 ~ 1.50% 이하')
        self.assertIn('F26:I26', {str(rng) for rng in worksheet.merged_cells.ranges})
        self.assertEqual(worksheet.row_dimensions[26].height, 20.0)
        self.assertEqual(worksheet['C27'].value, '* Tolerance ±10%')
        for ref in ('C24', 'C25', 'F25', 'C26', 'F26', 'C27'):
            self.assertEqual(worksheet[ref].font.sz, 9)
        self.assertIsNone(worksheet['A31'].value)

    def test_multiple_elements_expand_table_before_tolerance(self):
        worksheet = self.worksheet()
        limits = {'Cr': (18, 20), 'Ni': (8, 12), 'Mo': (2, 3), 'Mn': (0.9, 1.5)}

        Harness(limits)._apply_pmi_acceptance_criteria(worksheet)

        self.assertEqual([worksheet[f'C{row}'].value for row in range(26, 30)],
                         ['Chromium', 'Nickel', 'Molybdenum', 'Manganese'])
        self.assertEqual(worksheet['C30'].value, '* Tolerance ±10%')

    def test_remarks_area_merge_spanning_into_criteria_is_rebuilt(self):
        worksheet = self.worksheet()
        worksheet.merge_cells('C23:H39')
        worksheet['C23'] = 'Remarks body'

        Harness({'Mn': (0.90, 1.50)})._apply_pmi_acceptance_criteria(worksheet)

        self.assertEqual(worksheet['C24'].value, 'Acceptance Criteria(%) : SM355A')
        self.assertEqual(worksheet['C26'].value, 'Manganese')


if __name__ == '__main__':
    unittest.main()
