"""Resaving a loaded job must target its source, even after quantity changes."""
from pathlib import Path
import sys
from types import SimpleNamespace
from unittest.mock import Mock, patch
import unittest
import pandas as pd
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.views.daily_record_save import comparison_details, remember_source, save_prepared


class DailyRecordSaveTests(unittest.TestCase):
    def setUp(self):
        self.app = SimpleNamespace(root=Mock(), daily_usage_df=pd.DataFrame([
            {'Date':'2026-10-23','Site':'A','Usage':10},
            {'Date':'2026-10-23','Site':'A','Usage':20}]),
            transactions_df=pd.DataFrame(),materials_df=pd.DataFrame(),monthly_usage_df=pd.DataFrame(),
            sites=[],users=[],vehicles=[],daily_units=[],equipments=[],save_data=Mock(return_value=True))
        self.plan = {'records_to_save':[{'Date':'2026-10-23','Site':'A','Usage':15}]}
        def commit(plan, auto_save=False):
            self.app.daily_usage_df = pd.concat([self.app.daily_usage_df, pd.DataFrame(plan['records_to_save'])],ignore_index=True)
            return len(plan['records_to_save'])
        self.app._commit_usage_plan = commit
        remember_source(self.app, 0)

    def test_comparison_includes_all_companies_and_removed_materials(self):
        previous = [dict(Usage=10, 회사코드='A', NDT_침투제=2, OT='1,000'),
                    dict(Usage=0, 회사코드='B', NDT_침투제=1.25)]
        current = [dict(Usage=12, 회사코드='A', NDT_침투제=3, OT=1000)]
        rows = list(comparison_details(previous, current))
        self.assertIn(('수량', '10', '12', '+2'), rows)
        self.assertIn(('A · 침투제', '2', '3', '+1'), rows)
        self.assertIn(('B · 침투제', '1.25', '0', '-1.25'), rows)
        self.assertIn(('OT 합계(원)', '1,000', '1,000', '동일'), rows)

    def test_comparison_does_not_subtract_different_units(self):
        rows = list(comparison_details([dict(Usage=2, Unit='m')], [dict(Usage=3, Unit='mm')]))
        self.assertIn(('수량', '2', '3', '단위 변경'), rows)

    def test_cancel_keeps_edit_header_until_success(self):
        self.app.daily_edit_header = Mock()
        remember_source(self.app, 0)
        header = self.app.daily_edit_header.configure
        self.assertIn('수정 중  ·  2026-10-23  ·  A', header.call_args.kwargs['text'])
        with patch('site_apps.central.src.views.daily_record_save.choose_job',
                   side_effect=[None, ('edit', 0)]):
            self.assertEqual(save_prepared(self.app, self.plan), 0)
            self.assertEqual(header.call_count, 1)
            self.assertEqual(save_prepared(self.app, self.plan), 1)
        header.assert_called_with(text='공통 정보')

    def test_concurrent_change_to_sibling_prevents_overwrite(self):
        self.app.daily_usage_df['EntryTime'] = '09:00'
        remember_source(self.app, 0)
        def change_sibling(*args, **kwargs):
            self.app.daily_usage_df.loc[1, 'Usage'] = 30
            return 'edit', 0
        with patch('site_apps.central.src.views.daily_record_save.choose_job', side_effect=change_sibling):
            with self.assertRaisesRegex(ValueError, '함께 저장된 기록'):
                save_prepared(self.app, self.plan)
        self.assertEqual(self.app.daily_usage_df.Usage.tolist(), [10, 30])
        self.app.save_data.assert_not_called()

    def test_quantity_change_overwrites_only_loaded_record(self):
        with patch('site_apps.central.src.views.daily_record_save.choose_job',return_value=('edit', 0)):
            self.assertEqual(save_prepared(self.app,self.plan),1)
        self.assertEqual(list(self.app.daily_usage_df['Usage']),[20,15])
        self.app.save_data.assert_called_once_with(require_primary=True)

    def test_choose_append_preserves_both_originals(self):
        with patch('site_apps.central.src.views.daily_record_save.choose_job',return_value=('add', None)):
            save_prepared(self.app,self.plan)
        self.assertEqual(list(self.app.daily_usage_df['Usage']),[10,20,15])

    def test_cancel_does_not_mutate(self):
        with patch('site_apps.central.src.views.daily_record_save.choose_job',return_value=None):
            self.assertEqual(save_prepared(self.app,self.plan),0)
        self.assertEqual(list(self.app.daily_usage_df['Usage']),[10,20])
        self.app.save_data.assert_not_called()

    def test_failed_overwrite_restores_original_and_source_for_retry(self):
        self.app.save_data.return_value = False
        with patch('site_apps.central.src.views.daily_record_save.choose_job',return_value=('edit', 0)):
            with self.assertRaises(RuntimeError): save_prepared(self.app,self.plan)
        self.assertEqual(list(self.app.daily_usage_df['Usage']),[10,20])
        self.assertIsNotNone(self.app._daily_edit_source)

    def test_stale_source_cannot_overwrite_another_record(self):
        self.app.daily_usage_df.loc[0,'Usage'] = 99
        with self.assertRaises(ValueError): save_prepared(self.app,self.plan)
        self.app.save_data.assert_not_called()

    def test_fresh_exact_duplicate_requires_confirmation(self):
        self.app._daily_edit_source = None
        plan = {'records_to_save':[{'Date':'2026-10-23','Site':'A','Usage':10}]}
        with patch('site_apps.central.src.views.daily_record_save.choose_job',return_value=None) as ask:
            self.assertEqual(save_prepared(self.app,plan),0)
        ask.assert_called_once()
        self.app.save_data.assert_not_called()

    def test_preserves_original_entry_time_and_client_id_on_overwrite(self):
        self.app.daily_usage_df['EntryTime'] = ['2026-10-23 09:00:00', '2026-10-23 10:00:00']
        self.app.daily_usage_df['ClientRequestID'] = ['REQ-001', 'REQ-002']
        remember_source(self.app, 0)
        new_plan = {'records_to_save': [{'Date': '2026-10-23', 'Site': 'A', 'Usage': 15, 'EntryTime': '2026-10-23 12:00:00'}]}
        with patch('site_apps.central.src.views.daily_record_save.choose_job', return_value=('edit', 0)):
            self.assertEqual(save_prepared(self.app, new_plan), 1)
        self.assertEqual(self.app.daily_usage_df.iloc[-1]['EntryTime'], '2026-10-23 09:00:00')
        self.assertEqual(self.app.daily_usage_df.iloc[-1]['ClientRequestID'], 'REQ-001')

    @patch('site_apps.central.src.views.daily_record_save.choose_job')
    def test_choose_second_duplicate_without_loading_preserves_first(self, choose):
        self.app._daily_edit_source = None
        df = self.app.daily_usage_df
        df.index = [20, 42]
        df['Usage'] = ['15.0', 15]
        df['장비명'] = ['MX2', 'JIREH']
        df['EntryTime'] = ['2026-10-23 09:00:00', '2026-10-23 10:00:00']
        df['ClientRequestID'] = ['first', 'second']
        choose.return_value = ('edit', 1)
        self.assertEqual(save_prepared(self.app, self.plan, 'edit'), 1)
        self.assertEqual([r['장비명'] for r in choose.call_args.args[2]], ['MX2', 'JIREH'])
        self.assertEqual(self.app.daily_usage_df.ClientRequestID.tolist(), ['first', 'second'])
        self.assertEqual(self.app.daily_usage_df.iloc[0]['장비명'], 'MX2')

    def test_edit_without_candidate_never_inserts(self):
        self.app._daily_edit_source = None
        with self.assertRaises(ValueError):
            save_prepared(self.app, self.plan, 'edit')
        self.app.save_data.assert_not_called()

    def test_paut_edit_preserves_other_inspection_and_id(self):
        for index in (0, 1):
            self.app.daily_usage_df = pd.DataFrame([
                dict(Date='2026-12-29', Site='A', EntryTime='2026-12-29 17:29:26',
                     검사방법='PAUT', 검사구분=kind, Usage=q, ClientRequestID=kind)
                for kind, q in [('ORI', 26.8116), ('REP', 0.5)]])
            remember_source(self.app, index)
            row = self.app.daily_usage_df.iloc[index].to_dict()
            row['Usage'] = 1.23
            with patch('site_apps.central.src.views.daily_record_save.choose_job', return_value=('edit', 0)):
                save_prepared(self.app, {'records_to_save':[row]}, 'edit')
            result = self.app.daily_usage_df
            self.assertEqual(result.Usage.tolist(), [0.5 if index == 0 else 26.8116, 1.23])
            self.assertEqual(result.ClientRequestID.tolist(), result['검사구분'].tolist())
            self.assertEqual(result.iloc[-1]['수량'], 1.23)
            self.assertIn('Usage', result.iloc[-1]['_PendingPcEdit'])

    def test_edit_preserves_other_sites_and_request_ids_at_same_time(self):
        row = dict(Date='2026-10-23', Site='A', EntryTime='09:00:00', ClientRequestID='job1', Usage=10)
        self.app.daily_usage_df = pd.DataFrame([
            row, dict(row, Usage=5), dict(row, Site='B', Usage=20),
            dict(row, ClientRequestID='job2', Usage=30), dict(row, ClientRequestID=None, Usage=40)])
        remember_source(self.app, 0)
        with patch('site_apps.central.src.views.daily_record_save.choose_job', return_value=('edit', 0)):
            self.assertEqual(save_prepared(self.app, self.plan), 1)
        self.assertEqual(list(self.app.daily_usage_df['Usage']), [20, 30, 40, 15])

    def test_edit_second_candidate_preserves_typed_rows_at_same_time(self):
        row = dict(Date='2026-10-23', Site='A', EntryTime='09:00', Usage=10)
        self.app.daily_usage_df = pd.DataFrame([
            dict(row, 검사구분='ORI'), dict(row, Usage=20), dict(row, 검사구분='REP', Usage=5)])
        remember_source(self.app, 1)
        with patch('site_apps.central.src.views.daily_record_save.choose_job', return_value=('edit', 0)):
            save_prepared(self.app, self.plan)
        self.assertEqual(self.app.daily_usage_df.Usage.tolist(), [10, 5, 15])

    def test_drops_all_sibling_records_sharing_same_entry_time(self):
        # Suppose a prior save split into 2 rows sharing the same EntryTime
        self.app.daily_usage_df = pd.DataFrame([
            {'Date': '2026-10-23', 'Site': 'A', 'Usage': 10, 'EntryTime': '2026-10-23 09:00:00'},
            {'Date': '2026-10-23', 'Site': 'A', 'Usage': 5,  'EntryTime': '2026-10-23 09:00:00'},
            {'Date': '2026-10-23', 'Site': 'A', 'Usage': 20, 'EntryTime': '2026-10-23 10:00:00'},
        ])
        remember_source(self.app, 0)
        new_plan = {'records_to_save': [{'Date': '2026-10-23', 'Site': 'A', 'Usage': 15}]}
        with patch('site_apps.central.src.views.daily_record_save.choose_job', return_value=('edit', 0)):
            self.assertEqual(save_prepared(self.app, new_plan), 1)
        # Both row 0 and row 1 should have been dropped, leaving row 2 and the new row
        self.assertEqual(list(self.app.daily_usage_df['Usage']), [20, 15])


if __name__ == '__main__': unittest.main()
