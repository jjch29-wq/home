from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))

from site_apps.central.src.views.inout_view import inout_chemical_quantities


class InoutChemicalColumnTests(unittest.TestCase):
    def test_mt_parent_uses_model_name_for_named_column(self):
        result = inout_chemical_quantities(
            'MT약품', {'품목명': 'MT약품', '모델명': '백색페인트'}, -3,
        )
        self.assertEqual(result, {'NDT_백색페인트': -3})

    def test_pt_parent_uses_model_name_for_named_column(self):
        result = inout_chemical_quantities(
            'PT약품', {'품목명': 'PT약품', '모델명': '침투제'}, 2,
        )
        self.assertEqual(result, {'NDT_침투제': 2})

    def test_non_chemical_keeps_general_quantity(self):
        self.assertEqual(
            inout_chemical_quantities('필름', {'품목명': '필름', '모델명': 'MX125'}, 5),
            {},
        )


if __name__ == '__main__':
    unittest.main()
