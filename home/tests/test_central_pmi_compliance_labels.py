import unittest

from site_apps.central.src.reports.report_extraction_mixin import ReportExtractionMixin


class Var:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value


class Harness(ReportExtractionMixin):
    def to_float(self, value):
        try:
            return float(value)
        except (TypeError, ValueError):
            return 0.0

    def _get_val_ci(self, item, key):
        return next((value for name, value in item.items() if name.lower() == key.lower()), None)

    def populate_preview(self, *_args, **_kwargs):
        pass

    def log(self, *_args, **_kwargs):
        pass


class PMIComplianceLabelTests(unittest.TestCase):
    def test_match_and_low_element_labels_preserve_instrument_result(self):
        app = Harness()
        app.element_filters = [{'key': Var('Mn'), 'min': Var('0.90'), 'max': Var('1.50')}]
        app.extracted_data = [
            {'Mn': 1.05, 'Result': 'ALL MATCH'},
            {'Mn': 0.35, 'Result': 'General Metals'},
        ]

        app.evaluate_pmi_data_compliance(show_msg=False)

        self.assertEqual(app.extracted_data[0]['Grade'], 'MATCH')
        self.assertEqual(app.extracted_data[1]['Grade'], 'OUT OF SPEC (LOW Mn)')
        self.assertEqual(app.extracted_data[0]['InstrumentResult'], 'ALL MATCH')
        self.assertEqual(app.extracted_data[1]['InstrumentResult'], 'General Metals')


if __name__ == '__main__':
    unittest.main()
