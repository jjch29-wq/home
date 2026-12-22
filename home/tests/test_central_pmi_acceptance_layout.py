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

        self.assertEqual(worksheet['A28'].value, 'Manganese')
        self.assertEqual(worksheet['A29'].value, '* Tolerance ±10%')
        self.assertIsNone(worksheet['A31'].value)

    def test_multiple_elements_expand_table_before_tolerance(self):
        worksheet = self.worksheet()
        limits = {'Cr': (18, 20), 'Ni': (8, 12), 'Mo': (2, 3), 'Mn': (0.9, 1.5)}

        Harness(limits)._apply_pmi_acceptance_criteria(worksheet)

        self.assertEqual([worksheet[f'A{row}'].value for row in range(28, 32)],
                         ['Chromium', 'Nickel', 'Molybdenum', 'Manganese'])
        self.assertEqual(worksheet['A32'].value, '* Tolerance ±10%')


if __name__ == '__main__':
    unittest.main()
