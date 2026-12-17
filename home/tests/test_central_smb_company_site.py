from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))

from site_apps.central.src.views.daily_usage_view import smb_company_site_selection


class SmbCompanySiteTests(unittest.TestCase):
    def test_new_contractor_is_added_and_fills_blank_site(self):
        selected, sites = smb_company_site_selection('압감속기', '', '', ['나라삼양감속기'])
        self.assertEqual(selected, '압감속기')
        self.assertEqual(sites, ['나라삼양감속기', '압감속기'])

    def test_next_contractor_replaces_only_previous_automatic_site(self):
        selected, _ = smb_company_site_selection('새 업체', '압감속기', '압감속기', ['압감속기'])
        self.assertEqual(selected, '새 업체')

    def test_custom_site_is_not_overwritten(self):
        selected, sites = smb_company_site_selection('압감속기', '인천 1공장', '', [])
        self.assertEqual(selected, '인천 1공장')
        self.assertEqual(sites, ['압감속기'])


if __name__ == '__main__':
    unittest.main()
