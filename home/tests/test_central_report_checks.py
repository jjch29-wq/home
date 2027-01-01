import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src import daily_work_log_tab as log
from site_apps.central.src.services.monthly_report_manager import MonthlyReportManager, ReportCancelled
from site_apps.central.src.services.report_checks import check_report


def day(before, work, total, joint='HT-S01', stage='1차'):
    return {
        'qty_data': {'MT_전체(주간)': {'전일누계': before, '금일작업': work, '총누계': total}},
        'ndt_results': [{'검사방법': 'MT', '업체': 'A', '라인번호': 'L1',
                         'Joint No.': joint, 'MT': work, '핫태핑차수': stage}],
    }


class ReportChecks(unittest.TestCase):
    def setUp(self):
        self.manager = MonthlyReportManager('unused')
        self.history = {'2026-11-20': day(0, 1, 1), '2026-12-01': day(1, 2, 3, stage='2차')}

    def check(self, scope='cumulative', expected=None):
        dates = sorted(self.history)
        summary = self.manager._monthly_quantities(self.history, dates, '2026-12')
        return check_report(self.history, dates, '2026-12', scope, summary,
                            expected or {}, self.manager._is_paut_retest)

    def test_tapping_stages_and_monthly_scope(self):
        self.assertEqual(self.check(), [])
        self.assertEqual(self.check('month'), [])
        self.history['2026-12-01'] = day(1, 2, 3)
        self.assertIn('중복 후보', self.check()[0])
        self.assertEqual(self.check('month'), [])
        self.history['2026-12-01']['ndt_results'][0]['검사구분'] = '재검사'
        self.assertEqual(self.check(), [])

    def test_carry_in_and_reconciliation(self):
        self.history['2026-12-01'] = day(4, 2, 7)
        self.history['2026-12-01']['ndt_results'][0]['MT'] = '1.8'
        lines = '\n'.join(self.check('month', {'MT_전체(주간)': '5'}))
        for label in ('2026-11-20 총누계', '전일누계+금일작업', '전월누계+금월작업',
                      '검사 상세 / 금일작업', '상세 합계 / 물량표', '예상량 초과'):
            self.assertIn(label, lines)

    def test_bad_input_and_missing_company(self):
        row = self.history['2026-12-01']['ndt_results'][0]
        row['MT'] = 'NaN'
        self.assertIn('수량 확인', self.check()[0])
        row.update(MT=2, 업체='')
        self.assertIn('업체 누락', self.check()[0])

    def test_rt_correction_is_visible_and_saved_values_unchanged(self):
        from site_apps.central.src.rt_quantities import corrected_rt_history
        saved = {'2026-12-01': {
            'qty_data': {'RT_80A이하': {'금일작업': 5, '총누계': 5}},
            'ndt_results': [{'업체': 'A', '검사방법': 'RT', '관경': '80A', 'RT_OR': '3'}]}}
        history = corrected_rt_history(saved)
        summary = self.manager._monthly_quantities(history, sorted(history), '2026-12')
        issues = check_report(history, sorted(history), '2026-12', 'month', summary, {},
                              self.manager._is_paut_retest, saved)
        self.assertIn('금일작업 저장값 / RT 보정값', '\n'.join(issues))
        self.assertEqual(saved['2026-12-01']['qty_data']['RT_80A이하']['금일작업'], 5)

    def test_cancel_before_excel_preserves_existing_output(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / 'history.json'
            template = Path(folder) / 'template.xlsx'
            output = Path(folder) / 'output.xlsx'
            template.touch()
            output.write_bytes(b'old')
            self.history['2026-12-01'] = day(1, 2, 5)
            source.write_text(json.dumps(self.history), encoding='utf8')
            confirm = Mock(return_value=False)
            with self.assertRaises(ReportCancelled):
                MonthlyReportManager(str(template)).generate_report(
                    str(source), '2026-12', str(output), confirm_checks=confirm)
            self.assertEqual(confirm.call_args.args[1], '2026-12-01')
            self.assertEqual(output.read_bytes(), b'old')

    def test_expected_quantity_overrun_alone_does_not_trigger_confirm_popup(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / 'history.json'
            template = Path(folder) / 'template.xlsx'
            output = Path(folder) / 'output.xlsx'
            openpyxl.Workbook().save(template)
            # Clean data with no reconciliation errors, only exceeding expected quantity (3 > 1)
            source.write_text(json.dumps(self.history), encoding='utf8')
            manager = MonthlyReportManager(str(template))
            manager._has_custom_reference_data = True
            manager.expected_quantities = {'MT_전체(주간)': '1'}
            confirm = Mock(return_value=False)
            # Even if template lacks sheets and fails later, confirm_checks must NOT be called for overrun alone.
            try:
                manager.generate_report(
                    str(source), '2026-12', str(output), confirm_checks=confirm
                )
            except Exception:
                pass
            confirm.assert_not_called()

    def test_change_before_replace_keeps_old_file(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'report.xlsx'
            path.write_bytes(b'old')
            with self.assertRaises(ValueError):
                self.manager._save_workbook_with_fallback(
                    openpyxl.Workbook(), path, Mock(side_effect=ValueError('changed')))
            self.assertEqual(path.read_bytes(), b'old')
            self.assertEqual(list(Path(folder).iterdir()), [path])

    @patch.object(log, 'get_data_connection_error', return_value=None)
    def test_previous_five_daily_versions(self, _):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'history.json'
            editor = Mock(history_path=str(path), _history_cache_mtime=None)
            for n in range(7):
                log.DailyWorkLogTab.save_history(editor, {'2026-12-01': {'version': n}})
            files = [path, *sorted(path.parent.glob('history.json.backup*'))]
            self.assertEqual([json.loads(p.read_text())['2026-12-01']['version'] for p in files],
                             [6, 5, 4, 3, 2, 1])


if __name__ == '__main__':
    unittest.main()
