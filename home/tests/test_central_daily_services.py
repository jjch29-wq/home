"""Regression cases for daily input, fee calculation and workbook preparation."""
import hashlib
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services import data_loader, workbook_save, workbook_state
from site_apps.central.src.services.daily_input import FIELDS, first_issue, number
from site_apps.central.src.services.daily_inspection_fee import calculate_fee, contract_key, adjustment_factor


class DailyServiceTests(unittest.TestCase):
    def test_form_zero_and_invalid_numbers(self):
        values = {key: '1' for key, _ in FIELDS}
        values['ent_daily_unit_price'] = '0'
        self.assertEqual(first_issue(values), (None, ''))
        values['ent_daily_test_amount'] = '0'
        self.assertEqual(first_issue(values)[0], 'ent_daily_test_amount')
        self.assertEqual(number('1,500.5', '검사량'), 1500.5)
        self.assertEqual(number('', '선택'), 0)
        for invalid in ('', 'inf', 'nan', '-0.1', 'A'):
            with self.assertRaises(ValueError):
                number(invalid, '검사량', required=True)

    def test_contract_keys_and_factors(self):
        self.assertEqual(contract_key('PAUT', '', '300A 이상 (1.0)'), 'PAUT_300A 이상')
        self.assertEqual(contract_key('RT', '6', ''), 'RT_3 1/3 x 6"')
        self.assertEqual(contract_key('RT', '12', ''), 'RT_3 1/3 x 12"')
        self.assertEqual(contract_key('MT', '', ''), 'MT_MT')
        self.assertAlmostEqual(adjustment_factor('RT', '(1.3)', '(2.2)', ''), 2.86)
        self.assertAlmostEqual(adjustment_factor('UT', '', '(1.2)', '(1.7)'), 2.04)
        self.assertEqual(adjustment_factor('PT', '', '', '(1.4)'), 1.4)

    def test_round_unit_before_multiplying(self):
        fee = calculate_fee(method='PT', quantity=1.5, source='', thickness='', pipe='(1.2)',
                            material='', location='핫태핑', work_time='일반',
                            overhead_percent='110', technical_percent='20',
                            material_cost={'PT_PT': 3, 'PT': 7},
                            labor_cost={'열배관': {'일반': {'PT_PT': 101, 'PT': 999}}})
        # Unit components: 3 + 121 + 133 + 50 = 307.
        self.assertEqual((fee.unit_price, fee.subtotal), (307, 460))
        self.assertEqual((fee.material, fee.labor, fee.overhead, fee.technical), (4, 181, 199, 75))
        self.assertAlmostEqual(fee.adjusted_quantity, 1.8)

    def test_legacy_rates_and_optional_percentages(self):
        fee = calculate_fee(method='MT', quantity=2, source='', thickness='', pipe='',
                            material='', location='PAD', work_time='야간',
                            overhead_percent='', technical_percent='NaN',
                            material_cost={'MT': 10}, labor_cost={'야간': {'MT': 20}})
        self.assertEqual((fee.unit_price, fee.subtotal), (30, 60))

    def test_snapshot_does_not_mutate_editor(self):
        app = SimpleNamespace(materials_df=pd.DataFrame({
            'MaterialID': ['01', '1,234', '표기'], 'Active': ['1', '', '0']}))
        original = app.materials_df.copy()
        frames = workbook_save.prepare_frames(app)
        self.assertEqual(frames['Materials']['MaterialID'].tolist(), [1, 1234, '표기'])
        self.assertEqual(frames['Materials']['Active'].tolist(), [1, 1, 0])
        pd.testing.assert_frame_equal(original, app.materials_df)

    def test_versions_for_missing_and_large_files(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'input.bin'
            self.assertIsNone(workbook_state.version(path))
            raw = b'x' * (1024 * 1024 + 13)
            path.write_bytes(raw)
            self.assertEqual(workbook_state.version(path), hashlib.sha256(raw).hexdigest())

    def test_path_failure_blocks_save(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / 'unavailable.xlsx'
            app = SimpleNamespace(db_path=str(target), show_error_dialog=Mock(),
                                  refresh_inquiry_filters=Mock())
            with patch.object(data_loader, 'resolve_workbooks', side_effect=PermissionError):
                data_loader.load_data_impl(app)
            self.assertTrue(app._inventory_load_failed)
            self.assertFalse(data_loader.save_data_impl(app))
            self.assertFalse(target.exists())
