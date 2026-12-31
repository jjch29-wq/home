from pathlib import Path
import json
import sys
import unittest
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src import daily_work_log_tab as log
from site_apps.central.src.services.billing_claim_history import claim_snapshot, compare_claims
from site_apps.central.src.services.history_restore import (
    backup_paths, decode_history, describe_changes, restore_selected,
)
from site_apps.central.src.services.work_overview import stock_checks, report_cross_checks


class Reconciliation(unittest.TestCase):
    def setUp(self):
        self.date = '2026-12-02'
        item = {'검사방법': 'MT', 'MT': '0.625', '업체': 'A', '라인번호': 'L1', '구간': 'Sec.08'}
        self.history = {self.date: {'ndt_results': [item, item]}}
        self.record = dict(date=self.date, company='A', section='Sec.08', line='L1', ndt_type='MT',
                           work_time='일반', material_type='MT', qty='1.25', loc_type='열배관')

    def check(self, records, claims=None, month='2026-12', cumulative=False):
        config = {'BILLING_RECORDS': records, 'BILLING_STATE': {'claims': claims or {}}}
        return compare_claims(self.history, config, month, cumulative)

    def test_closed_and_draft_are_separate(self):
        closed = {'2': claim_snapshot([self.record])}
        self.assertEqual(self.check([], closed), [])
        self.assertEqual(self.check([self.record]), [])
        issue, = self.check([self.record], closed)
        self.assertIn('중복 확인', issue)
        self.assertIn('2회', issue)
        self.assertIn('수량 차이', self.check([dict(self.record, qty=2)])[0])

    def test_scope_and_identity(self):
        self.assertEqual(self.check([], month='2027-01'), [])
        self.assertIn('기성 미등록', self.check([], month='2027-01', cumulative=True)[0])
        for key in ('company', 'line', 'section', 'work_time', 'work_category', 'material_type'):
            with self.subTest(key=key):
                issues = self.check([dict(self.record, **{key: '다름'})])
                self.assertEqual(len(issues), 2)
                self.assertIn('일보 내역 없음', ' '.join(issues))
                self.assertIn('기성 미등록', ' '.join(issues))

    @patch('site_apps.central.src.services.work_overview.stock_checks',
           return_value=(['필름 하한 미만'], ['자동 차감 차이']))
    def test_combined_checks_keep_stock_when_claims_are_unreadable(self, checks):
        with TemporaryDirectory() as folder, patch(
                'site_apps.central.src.data_sync.get_business_data_dir', return_value=folder):
            config = Path(folder) / 'config.json'
            config.write_text('{"BILLING_RECORDS":[]}')
            issues = report_cross_checks(None, self.history, '2026-12', 'month')
            self.assertIn('기성 미등록', issues[0])
            self.assertEqual(issues[1:], ['[현재 재고] 필름 하한 미만', '[입출고] 자동 차감 차이'])
            checks.assert_called_once_with(None, '2026-12', False)
            config.write_text('{broken')
            issues = report_cross_checks(None, self.history, '2026-12', 'cumulative')
            self.assertIn('대조 실패', issues[0])
            self.assertEqual(len(issues), 3)
            self.assertEqual(config.read_text(), '{broken')

    @patch('site_apps.central.src.services.work_overview.review_stock')
    def test_inventory_is_current_but_movements_use_report_dates(self, review):
        review.return_value = ([dict(name='필름', model='', warehouse='A', current_stock=-1,
                                     limit=2, flags=['음수 재고'])],
                               [dict(day=day, site='현장', mid='A', flags=['자동 차감 차이'])
                                for day in ('2026-11-01', self.date, '2027-01-01', '')])
        items, entries = stock_checks(None, '2026-12')
        self.assertIn('음수 재고', items[0])
        self.assertEqual(len(entries), 2)
        self.assertEqual(len(stock_checks(None, '2026-12', True)[1]), 3)
        self.assertEqual(len(stock_checks(None)[1]), 4)


class RestoreTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.live = Path(tmp.name) / 'daily_work_history.json'
        self.path = backup_paths(self.live)[0]
        self.original = b'{"2026-12-01":{"remarks":"live"},"2026-12-02":{"remarks":"old"}}'
        self.saved = b'{"2026-12-01":{"remarks":"saved"},"2026-12-03":{"remarks":"new"}}'
        self.live.write_bytes(self.original)
        self.path.write_bytes(self.saved)
        self.editor = Mock(history_path=str(self.live), _log_baseline={})
        self.editor._capture_log_input.return_value = {}
        self.editor.save_history = log.DailyWorkLogTab.save_history.__get__(self.editor)
        connection = patch.object(log, 'get_data_connection_error', return_value=None)
        connection.start()
        self.addCleanup(connection.stop)

    def restore(self):
        restore_selected(self.editor, self.path, self.saved, self.original)

    def test_restore_and_undo(self):
        diff = describe_changes(self.original, decode_history(self.saved))
        self.assertEqual([line.split()[-1] for line in diff], ['추가', '삭제', '변경'])
        self.restore()
        self.assertEqual(json.loads(self.live.read_bytes()), json.loads(self.saved))
        self.assertEqual(self.path.read_bytes(), self.original)
        restore_selected(self.editor, self.path, self.original, self.live.read_bytes())
        self.assertEqual(json.loads(self.live.read_bytes()), json.loads(self.original))

    def test_stale_preview_or_unsaved_edits(self):
        self.editor._capture_log_input.return_value = {'draft': 'new'}
        with self.assertRaisesRegex(ValueError, '미저장'):
            self.restore()
        self.editor._capture_log_input.return_value = {}
        self.live.write_bytes(self.original + b' ')
        with self.assertRaisesRegex(ValueError, '작업일보가 변경'):
            self.restore()
        self.path.write_bytes(self.saved + b' ')
        with self.assertRaisesRegex(ValueError, '백업이 바뀌'):
            self.restore()
        self.assertEqual(self.live.read_bytes(), self.original + b' ')

    def test_invalid_backups(self):
        for raw in (b'{}', b'[]', b'{"2026-02-30":{}}', b'{"2026-01-01":{"ndt_results":[1]}}',
                    b'{"2026-01-01":{"remarks":"a","remarks":"b"}}'):
            with self.assertRaises(ValueError):
                decode_history(raw)

    def test_corrupt_original_kept_for_recovery(self):
        self.live.write_bytes(b'{broken')
        restore_selected(self.editor, self.path, self.saved, b'{broken')
        self.assertEqual(self.path.read_bytes(), b'{broken')
        self.assertEqual(json.loads(self.live.read_bytes()), json.loads(self.saved))


if __name__ == '__main__':
    unittest.main()
