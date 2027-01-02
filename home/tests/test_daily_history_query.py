import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services.daily_history_query import HistoryQuery, date_bounds, filter_history


class DailyHistoryQueryTests(unittest.TestCase):
    def setUp(self):
        self.records = pd.DataFrame([
            dict(Date='2026.12.31', EntryTime='2026-12-31 08:00', MaterialID=1,
                 User='김 민수(야간)', WorkTime='(야간)', User2='박준', WorkTime2='(주간)',
                 성적서번호='RT-100', 보조장비='A[2]', 검사방법='RT'),
            dict(Date=pd.Timestamp('2026-12-31'), EntryTime='2026-12-31 11:00',
                 MaterialID=2, User='김민수', WorkTime='(주간)', 검사방법='MT'),
            dict(Date='2027-01-01', MaterialID=2),
        ], index=[41, 22, 56])

    def find(self, **kwargs):
        return filter_history(self.records, HistoryQuery(**kwargs),
                              *date_bounds('2026-12-31', '2026-12-31'),
                              {1: '필름', 2: '필름 B'}.get)

    def test_preserve_source_and_sort_by_entry_time(self):
        original = self.records.copy(deep=True)
        self.assertEqual(list(self.find().index), [22, 41])
        pd.testing.assert_frame_equal(self.records, original)

    def test_crew_filters_match_the_same_person(self):
        self.assertEqual(list(self.find(worker='김민수', shift='주간').index), [22])
        self.assertEqual(list(self.find(worker='박준', shift='주간').index), [41])
        self.assertTrue(self.find(worker='박준', shift='야간').empty)

    def test_exact_and_partial_material(self):
        self.assertEqual(list(self.find(material='필름', exact_material=True).index), [41])
        self.assertEqual(list(self.find(material='필름').index), [22, 41])

    def test_power_search_and_literal_equipment(self):
        self.assertTrue(self.find(search='RT-100').empty)
        rows = self.find(power_history=True, search='rt-100 필름', equipment='[2]', method='rt')
        self.assertEqual(list(rows.index), [41])

    def test_excel_dates_and_end_boundary(self):
        serial = (pd.Timestamp('2026-12-31') - pd.Timestamp('1899-12-30')).days
        self.records['Date'] = [serial, str(serial), pd.Timestamp('2026-12-31 23:59:59.999')]
        self.assertEqual(list(self.find().index), [56, 22, 41])
