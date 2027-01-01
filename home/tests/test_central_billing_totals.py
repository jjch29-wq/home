import ast
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services.billing_totals import grouped_billing_totals, grouped_supply_amount
from site_apps.central.src.services.billing_summary import applied_group_amounts


def record(qty, price, method='PAUT', material='300A 이상', work_time='일반'):
    return dict(qty=qty, unit_price=price, ndt_type=method, material_type=material,
                work_time=work_time, loc='[열배관] 중앙지사',
                subtotal=int(Decimal(str(qty)) * price))


class BillingTotalsTest(unittest.TestCase):
    def test_log_forecast_is_independent_of_imported_rows(self):
        from unittest.mock import Mock, patch, mock_open
        from site_apps.central.src import ndt_billing_tab as billing
        app = SimpleNamespace(
            forecast_start=Mock(), log_period=Mock(), loc_type_var=Mock(), claims={},
            _work_log_rows=Mock(return_value=[record(1, 1000)]),
            _inspection_supply=Mock(return_value=1000), records=[record(9, 1000)])
        app.forecast_start.get.return_value = '2026-11-26'
        app.loc_type_var.get.return_value = '열배관'
        with patch.object(billing, 'get_history_path', return_value='sample.json'), patch(
                'builtins.open', mock_open(read_data='{"2026-12-24": {}}')):
            billing.NDTCalculatorTab._refresh_log_forecast(app)
            app._work_log_rows.assert_called_once_with({'2026-12-24': {}}, '2026-11-26', '2026-12-24')
            self.assertEqual(app._log_supply, 1000)
            self.assertEqual(app.records[0]['qty'], 9)
            app.forecast_start.get.return_value = 'invalid'
            billing.NDTCalculatorTab._refresh_log_forecast(app)
            self.assertIsNone(app._log_supply)

    def test_previous_claim_requires_both_quantity_and_amount(self):
        from site_apps.central.src.ndt_billing_tab import matches_previous_claim
        rows = [record(2.5, 1000)]
        key = next(iter(grouped_billing_totals(rows, {})))
        fields = {'p_qty': SimpleNamespace(get=lambda: '2.5000'),
                  'prev': SimpleNamespace(get=lambda: '2,500')}
        contracts = {key: fields}
        self.assertTrue(matches_previous_claim(rows, contracts))
        self.assertFalse(matches_previous_claim([], contracts))
        self.assertFalse(matches_previous_claim([record(1, 2500)], contracts))
        fields['prev'] = SimpleNamespace(get=lambda: '2,499')
        self.assertFalse(matches_previous_claim(rows, contracts))

    def test_quantity_is_summed_before_truncation(self):
        rows = [record(qty, 201863) for qty in
                (10.2136, 10.2136, 4.0024, 4.4686, 17.8744, 17.8744, 3.0018, 11.0066)]
        self.assertEqual(sum(r['subtotal'] for r in rows), 15877612)
        self.assertEqual(grouped_supply_amount(rows, {}), 15877615)
        mt = [record(qty, 75433, 'MT', 'MT') for qty in (.8784, 18.6816, 6.2)]
        self.assertEqual(sum(r['subtotal'] for r in mt), 1943153)
        self.assertEqual(grouped_supply_amount(mt, {}), 1943154)

    def test_different_shift_and_material_remain_separate(self):
        rows = [record(1, 201863), record(1, 284015, work_time='야간'),
                record(6, 138793, 'RT', '3 1/3 x 6"')]
        self.assertEqual(len(grouped_billing_totals(rows, {})), 3)
        self.assertEqual(grouped_supply_amount(rows[:1], {}), 201863)
        self.assertEqual(grouped_supply_amount([], {}), 0)

    def test_ui_uses_grouped_amount_and_preserves_four_decimal_quantity(self):
        source = Path(__file__).resolve().parents[1] / 'src/site_apps/central/src/ndt_billing_tab.py'
        tree = ast.parse(source.read_text(encoding='utf-8'))
        method = next(n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)
                      and n.name == 'update_qty_summary')
        namespace = dict(grouped_billing_totals=grouped_billing_totals,
                         grouped_supply_amount=grouped_supply_amount)
        exec(compile(ast.Module(body=[method], type_ignores=[]), str(source), 'exec'), namespace)
        class Var:
            def set(self, value):
                self.value = value
        quantity, subtotal = Var(), Var()
        rows = [record(10.2136, 201863), record(10.2136, 201863)]
        app = SimpleNamespace(records=rows,
                              contract_vars={'열배관_일반_PAUT_300A 이상': {'curr_qty': quantity, 'c_price': 201863}},
                              subtotal_var=subtotal, export_billing_data=lambda: None)
        namespace['update_qty_summary'](app)
        self.assertEqual(quantity.value, '20.4272')
        self.assertIn(f'{grouped_supply_amount(rows, app.contract_vars):,}', subtotal.value)
        self.assertEqual(rows[0]['subtotal'], 2061747)

    def test_export_to_excel_uses_bulk_range_writes_and_calculation_control(self):
        source = Path(__file__).resolve().parents[1] / 'src/site_apps/central/src/services/ndt_billing_excel_exporter.py'
        text = source.read_text(encoding='utf-8')
        tree = ast.parse(text)
        method = next(n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef) and n.name == 'export_to_excel')
        method_src = ast.get_source_segment(text, method)
        self.assertIn('ScreenUpdating = False', method_src)
        self.assertIn('Calculation = -4135', method_src)
        self.assertIn('Calculation = -4105', method_src)
        self.assertIn('grp_data_rng.Value = cont_rows_batch', method_src)
        self.assertIn('sum_data_rng.Value = summary_rows_batch', method_src)

    def test_quantity_export_includes_shift_and_work_category_columns(self):
        source = Path(__file__).resolve().parents[1] / 'src/site_apps/central/src/services/ndt_billing_excel_exporter.py'
        text = source.read_text(encoding='utf-8')
        tree = ast.parse(text)
        method = next(n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef) and n.name == 'export_to_excel')
        method_src = ast.get_source_segment(text, method)
        self.assertIn('"주/야", "공사성격"', method_src)
        self.assertIn('r.get("근무구분", "")', method_src)
        self.assertIn('r.get("공사구분", "")', method_src)
        self.assertIn('work_category.removeprefix("건가-")', method_src)
        self.assertIn('ws_cont.Range("A4:M4")', method_src)

    def test_work_category_bands_share_company_unit_truncation(self):
        def value(amount):
            return {'qty': 1, 'places': 1, 'calculated_amt': amount}

        summaries = {
            'GS네오텍 [건가-개선]': {
                ('section', 'line', 'spec', 'M', 1): value(19571987),
                ('rt', 'line', 'spec', '매', 1): value(15124506),
            },
            'GS네오텍 [건가-추가]': {
                ('section', 'line', 'spec', 'M', 1): value(5036434),
                ('rt', 'line', 'spec', '매', 1): value(39849928),
            },
        }
        applied = applied_group_amounts(summaries)
        self.assertEqual(sum(applied.values()), 79582000)
        self.assertEqual(applied[('GS네오텍 [건가-개선]', 'M')], 19572000)
        self.assertEqual(applied[('GS네오텍 [건가-추가]', '매')], 39850000)


if __name__ == '__main__':
    unittest.main()
