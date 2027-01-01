import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace

import pandas as pd

from site_apps.central.src.services.data_loader import load_data_impl, normalize_and_coalesce_columns
from site_apps.central.src.services.work_overview import snapshot


class NormalizeAndCoalesceColumnsTests(unittest.TestCase):
    def test_vehicle_lookup_keeps_last_matching_day_site_and_material(self):
        from site_apps.central.src.services.data_loader import _apply_daily_vehicle_data
        daily = pd.DataFrame({
            'Date': pd.to_datetime(['2026-01-01 08:00', '2026-01-01 12:00', None, '2026-01-02 01:00']),
            'Site': ['A', ' A ', 'A', 'A'], 'MaterialID': [1, 1, 1, None],
            '차량번호': ['first', ' second ', 'invalid', 'unknown'], '주행거리': [1, 2, 3, 4],
        }, index=[9, 3, 1, 2])
        tx = pd.DataFrame({
            'Date': pd.to_datetime(['2026-01-01'] * 4 + [None, '2026-01-02', '2026-01-02']),
            'Site': ['A', ' A', 'B', 'A', 'A', 'A', 'A'],
            'MaterialID': [1, 1, 1, 2, 1, None, 1],
            **{key: 'keep' for key in ('차량번호', '주행거리', '차량점검', '차량비고')},
        }, index=[3, 3, 4, 5, 6, 7, 8])
        _apply_daily_vehicle_data(daily, tx)
        self.assertEqual(tx['차량번호'].tolist(), ['second', 'second'] + ['keep'] * 5)
        self.assertEqual(tx['주행거리'].tolist(), ['2', '2'] + ['keep'] * 5)
        self.assertEqual(tx['차량점검'].tolist(), ['', ''] + ['keep'] * 5)

    def test_legacy_model_and_missing_settings_never_write_during_load(self):
        from unittest.mock import Mock
        from site_apps.central.src.app import MaterialManager
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'inventory.xlsx'
            with pd.ExcelWriter(path, engine='openpyxl') as book:
                pd.DataFrame({'MaterialID': [1], '모델명': ['M1_S/N.998']}).to_excel(
                    book, sheet_name='Materials', index=False)
                pd.DataFrame({'Date': ['2026-01-02'], 'MaterialID': [1], 'Note': ['M1_S/N.998'],
                              'Type': ['IN'], 'Quantity': [1]}).to_excel(book, sheet_name='Transactions', index=False)
                pd.DataFrame({'Site': ['A'], 'Revenue': [123]}).to_excel(book, sheet_name='Budget', index=False)
            original = path.read_bytes()
            app = MaterialManager.__new__(MaterialManager)
            app.db_path = str(path)
            app.refresh_inquiry_filters = Mock()
            app.save_data = Mock()
            app.show_error_dialog = Mock()
            load_data_impl(app)
            app.show_error_dialog.assert_not_called()
            app.save_data.assert_not_called()
            self.assertEqual(path.read_bytes(), original)
            self.assertEqual(app.materials_df.at[0, 'SN'], '998')
            self.assertEqual(app.transactions_df.at[0, 'Note'], '')
            self.assertEqual(app.budget_df.at[0, 'Revenue'], 123)
            self.assertFalse(app.settings_df.empty)

    def test_rt_quality_cause_survives_workbook_round_trip(self):
        from datetime import date
        from unittest.mock import Mock
        from site_apps.central.src.app import MaterialManager
        from site_apps.central.src.services.data_loader import save_data_impl
        from site_apps.central.src.services.rt_quality_report import collect_rt_quality

        with TemporaryDirectory() as folder:
            app = MaterialManager.__new__(MaterialManager)
            app.bundle_dir = folder
            app.db_path = str(Path(folder) / 'Material_Inventory.xlsx')
            app.refresh_inquiry_filters = Mock()
            app.show_error_dialog = Mock(side_effect=AssertionError('unexpected file error'))
            app.save_data = Mock(side_effect=AssertionError('unexpected write on load'))
            load_data_impl(app)
            day = date(2026, 12, 31)
            app.daily_usage_df = pd.DataFrame([{
                'Date': day, 'Site': 'A', '검사방법': 'RT', 'Usage': 10, 'RTK_코드적용 부적합': 2,
            }])
            self.assertTrue(save_data_impl(app))
            saved = pd.read_excel(app.db_path, sheet_name='DailyUsage')
            self.assertEqual(saved.at[0, 'RTK_코드적용부적합'], 2)
            load_data_impl(app)
            self.assertTrue(app.daily_usage_df.columns.is_unique)
            self.assertEqual(app.daily_usage_df.at[0, 'RTK_코드적용 부적합'], 2)
            rows = collect_rt_quality(app.daily_usage_df, 'A', day, day)
            self.assertEqual(rows[0][1][8], 2)

    def test_first_run_dashboard_has_settings_without_creating_inventory(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'Material_Inventory.xlsx'
            app = SimpleNamespace(db_path=str(path), bundle_dir=folder,
                                  refresh_inquiry_filters=lambda: None, get_base_salaries=lambda: {})
            load_data_impl(app)
            data = snapshot(app)
            self.assertFalse(path.exists())
            self.assertFalse(app._inventory_load_failed)
            self.assertEqual(set(data.settings_df['Category']), {'Labor', 'Material', 'Expense', 'Outsource'})
            self.assertTrue(data.daily_usage_df.empty)

    def test_whitespace_variants_are_merged_without_losing_values(self):
        source = pd.DataFrame(
            [["first", None, 1], ["", "fallback", 2]],
            columns=["검사 방법", "검사방법", "Usage"],
        )

        result = normalize_and_coalesce_columns(source)

        self.assertTrue(result.columns.is_unique)
        self.assertEqual(result.columns.tolist(), ["검사방법", "Usage"])
        self.assertEqual(result["검사방법"].tolist(), ["first", "fallback"])
        self.assertEqual(result["Usage"].tolist(), [1, 2])

    def test_unique_columns_keep_their_values(self):
        source = pd.DataFrame({" Site ": ["A"], "Usage": [3]})

        result = normalize_and_coalesce_columns(source)

        self.assertEqual(result.columns.tolist(), ["Site", "Usage"])
        self.assertEqual(result.iloc[0].to_dict(), {"Site": "A", "Usage": 3})

    def test_empty_frame_also_gets_unique_columns(self):
        source = pd.DataFrame(columns=["검사 방법", "검사방법"])

        result = normalize_and_coalesce_columns(source)

        self.assertEqual(result.columns.tolist(), ["검사방법"])
        self.assertTrue(result.columns.is_unique)

    def test_normalized_frame_can_accept_a_new_record(self):
        source = pd.DataFrame(
            [["RT", None]],
            columns=["검사 방법", "검사방법"],
        )

        normalized = normalize_and_coalesce_columns(source)
        combined = pd.concat(
            [normalized, pd.DataFrame([{"검사방법": "PAUT"}])],
            ignore_index=True,
        )

        self.assertEqual(combined["검사방법"].tolist(), ["RT", "PAUT"])

    def test_load_handles_multiple_missing_material_ids_without_reindex_error(self):
        from unittest.mock import Mock
        from site_apps.central.src.app import MaterialManager

        with TemporaryDirectory() as folder:
            path = Path(folder) / 'inventory.xlsx'
            with pd.ExcelWriter(path, engine='openpyxl') as book:
                pd.DataFrame({
                    'MaterialID': [1, None, 'TEXT_ID', 1],
                    '모델명': ['OldModel', 'BlankA', 'BlankB', 'CurrentModel'],
                }).to_excel(book, sheet_name='Materials', index=False)
                pd.DataFrame({
                    'Date': ['2026-01-02', '2026-01-03'],
                    'MaterialID': [1, None],
                    'Note': ['CurrentModel', 'keep'],
                    'Type': ['IN', 'OUT'],
                    'Quantity': [1, 2],
                }).to_excel(book, sheet_name='Transactions', index=False)
            app = MaterialManager.__new__(MaterialManager)
            app.db_path = str(path)
            app.refresh_inquiry_filters = Mock()
            app.save_data = Mock()
            app.show_error_dialog = Mock()
            load_data_impl(app)
            app.show_error_dialog.assert_not_called()
            self.assertFalse(app._inventory_load_failed)
            self.assertEqual(app.transactions_df['Note'].tolist(), ['', 'keep'])


if __name__ == "__main__":
    unittest.main()
