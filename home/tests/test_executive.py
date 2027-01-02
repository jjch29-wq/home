import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services import executive as model


class ExecutiveTests(unittest.TestCase):
    def setUp(self):
        self.profile = SimpleNamespace(work_site_name='신인천', profile_id='sinincheon')
        self.frame = pd.DataFrame([
            dict(Site='신인천', Date='2026-12-02', ClientRequestID=model.power.PREFIX + key,
                 검사비=fee, 단가=100) for key, fee in [('a', 20), ('b', 100)]])
        self.claim = dict(round_no=1, supply=104, insurance=2, expense=1, vat=10, total=114,
                          lines=[dict(scope='1CC', method='MT', quantity='2', amount=101)],
                          sources=[dict(scope='1CC', method='MT', day='2026-12-02',
                                        id=key, quantity='1') for key in ('a', 'b')])

    def report(self):
        return model.power_rows(self.profile, self.frame,
                                {model.power.ALL_SCOPES_LABEL: (200, 137), '1CC': (100, 120)},
                                ['1CC', '2CC'], {'a': '1CC', 'b': '1CC'}, [self.claim])

    def test_source_allocation_and_budget_precedence(self):
        overall, rows, _ = self.report()
        self.assertEqual(overall, model.Metrics('신인천', 200, 101, 50, 137, 120))
        self.assertEqual(rows[0].profit, -20)
        self.assertEqual(overall.margin, 31.5)

    def test_invalid_links(self):
        self.claim['sources'][0]['day'] = '2026-12-01'
        with self.assertRaises(ValueError):
            self.report()
        self.frame.loc[1, 'ClientRequestID'] = self.frame.loc[0, 'ClientRequestID']
        with self.assertRaisesRegex(ValueError, '중복'):
            self.report()

    def test_budget_missing_cost(self):
        row = dict(Site='A', Actual_Revenue=200, Actual_LaborCost=100, Actual_Expense=0,
                   Actual_MaterialCost=0, Actual_OutsourceCost=20)
        values = model.budget_values(pd.DataFrame([row, dict(row, Site='B', Actual_Expense=None)]))
        self.assertEqual(values, {'A': (200, 137), 'B': (200, None)})
        result = model.total([model.Metrics(k, revenue=r, cost=c) for k, (r,c) in values.items()])
        self.assertEqual(result.revenue, 400)
        self.assertIsNone(result.profit)

    def test_preview_only_active_units(self):
        budgets = {}
        app = SimpleNamespace(site_profile=self.profile, daily_usage_df=self.frame, budget_df=pd.DataFrame())
        app._power_actual_preview = ('1CC', pd.Timestamp('2024-01-01'), pd.Timestamp('2027-01-02'),
                                     self.frame.copy(), app.budget_df.copy(), (351642, 683764))
        self.assertTrue(model.apply_preview(app, budgets))
        def combined():
            return model.power_rows(self.profile, self.frame, budgets, ['1CC', '2CC'],
                                    {'a': '1CC', 'b': '1CC'}, [])[0]
        self.assertEqual(combined().profit, -332122)
        self.frame.loc[1, '검사비'] = 321
        empty = {}
        model.apply_preview(app, empty)
        self.assertFalse(empty)
        self.frame.loc[1, 'ClientRequestID'] = ''
        self.frame.loc[1, 'Site'] = '2CC'
        self.assertIsNone(combined().profit)

    def test_snapshot(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'report.csv'
            row = model.Metrics('A', 100, cost=80)
            model.write_snapshot(path, 'central', row)
            self.assertEqual(model.read_snapshots([path], 'other')['central'][0], row)
            for paths, key in [([path], 'CENTRAL'), ([path, path], 'other')]:
                with self.assertRaises(ValueError):
                    model.read_snapshots(paths, key)

    def test_smb_report_auto_estimates_unconfirmed_company(self):
        from unittest.mock import patch
        from site_apps.central.src import site_profile
        with TemporaryDirectory() as folder:
            data_dir = Path(folder) / 'profiles' / 'smb_general' / 'data'
            data_dir.mkdir(parents=True)
            smb_profile = SimpleNamespace(
                profile_id='smb_general',
                display_name='중소업체 건별/일식 (공용재고)',
                site_type='smb_general',
                is_central=False,
                inventory_mode='shared',
            )
            daily_df = pd.DataFrame([{
                'Date': '2026-12-10',
                '업체명': '나라삼양감속기',
                'Site': '나라삼양감속기',
                '검사방법': 'MT',
                '검사량': 10.0,
                '단가': 34800.0,
                '출장비': 0.0,
                '일식': 0.0,
                '검사비': 348000.0,
                'User': '부장 주진철',
                'WorkTime': '08:00~17:00',
                'User2': '차장 김춘호',
                'WorkTime2': '08:00~17:00',
                '차량번호': '스타렉스 12가3456',
            }])
            from site_apps.central.src.services import client_contract_store
            with patch.object(site_profile, 'get_profile_data_dir', return_value=str(data_dir)), \
                 patch.object(client_contract_store, 'get_profile_data_dir', return_value=str(data_dir)):
                combined, details, notes = model.smb_report(smb_profile, daily_df, pd.DataFrame())
            self.assertEqual(combined.revenue, 348000)
            self.assertIsNotNone(combined.cost)
            self.assertGreater(combined.cost, 0)
            self.assertEqual(combined.profit, combined.revenue - combined.cost)
            self.assertEqual(len(details), 1)
            self.assertEqual(details[0].name, '나라삼양감속기')
            self.assertTrue(any('자동추정' in n for n in notes))

    def test_central_report_uses_pnl_and_billing_state(self):
        central_profile = SimpleNamespace(
            profile_id='central',
            display_name='한국지역난방 중앙지사',
            site_type='kdhc',
            is_central=True,
            inventory_mode='shared',
        )
        history = {
            '2026-12-10': {
                'ndt_results': [{
                    '시공사': '테스트시공사',
                    '검사방법': 'MT',
                    'MT': 10.0,
                    '규격': '200A',
                    '작업시간': '주간',
                }],
            },
        }
        daily_df = pd.DataFrame([{
            'Date': '2026-12-10',
            'Site': '중앙지사',
            'User': '부장 주진철',
            'WorkTime': '08:00~17:00',
            '검사비': 500000.0,
        }])
        billing_cfg = {
            'MATERIAL_COST': {'MT': 1000},
            'LABOR_COST': {'MT': 5000},
            'BILLING_STATE': {'total': {'prev': '100,000'}},
        }
        combined, details, notes = model.central_report(
            central_profile, daily_df, pd.DataFrame(),
            history=history, billing_cfg=billing_cfg,
        )
        self.assertEqual(combined.approved, 100000)
        self.assertIsNotNone(combined.cost)
        self.assertGreater(combined.cost, 0)
        self.assertEqual(len(details), 1)
        self.assertEqual(details[0].name, '2026-12 월계')
        self.assertTrue(any('감독일보' in n for n in notes))

    def test_all_profiles_report_and_dashboard_ui(self):
        import tkinter as tk
        from unittest.mock import patch
        from site_apps.central.src import site_profile
        from site_apps.central.src.views.executive import ExecutiveDashboard

        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(str(exc))
        root.withdraw()
        self.addCleanup(root.destroy)

        with TemporaryDirectory() as folder:
            root_dir = Path(folder)
            inv_path = root_dir / 'Material_Inventory.xlsx'
            smb_dir = root_dir / 'profiles' / 'smb_general' / 'data'
            sin_dir = root_dir / 'profiles' / 'sinincheon' / 'data'
            smb_dir.mkdir(parents=True)
            sin_dir.mkdir(parents=True)

            # Central workbook (shared inventory + central budget)
            with pd.ExcelWriter(inv_path, engine='openpyxl') as w:
                pd.DataFrame({'MaterialID': [1], '품목명': ['세척제']}).to_excel(w, sheet_name='Materials', index=False)
                pd.DataFrame(columns=['Date', 'MaterialID', 'Type', 'Quantity']).to_excel(w, sheet_name='Transactions', index=False)
                pd.DataFrame([{
                    'Site': '중앙지사', 'Actual_Revenue': 1000000, 'Actual_LaborCost': 400000,
                    'Actual_MaterialCost': 50000, 'Actual_Expense': 50000, 'Actual_OutsourceCost': 0,
                }]).to_excel(w, sheet_name='Budget', index=False)
                pd.DataFrame(columns=['Date', 'Site', '검사비']).to_excel(w, sheet_name='DailyUsage', index=False)

            # Sinincheon workbook
            sin_ops = sin_dir / 'Operations_Data.xlsx'
            with pd.ExcelWriter(sin_ops, engine='openpyxl') as w:
                pd.DataFrame([{
                    'Site': '1CC', 'Date': '2026-12-02', 'ClientRequestID': model.power.PREFIX + 'k1',
                    '검사비': 500000, '단가': 10000,
                }]).to_excel(w, sheet_name='DailyUsage', index=False)
                pd.DataFrame([{
                    'Site': '1CC', 'Actual_Revenue': 500000, 'Actual_LaborCost': 200000,
                    'Actual_MaterialCost': 20000, 'Actual_Expense': 30000, 'Actual_OutsourceCost': 0,
                }]).to_excel(w, sheet_name='Budget', index=False)

            # SMB in-memory daily record
            smb_daily = pd.DataFrame([{
                'Date': '2026-12-10', '업체명': '나라삼양감속기', 'Site': '나라삼양감속기',
                '검사방법': 'MT', '검사량': 10.0, '단가': 34800.0, '출장비': 0.0, '일식': 0.0,
                '검사비': 348000.0, 'User': '부장 주진철', 'WorkTime': '08:00~17:00',
            }])

            central_p = SimpleNamespace(profile_id='central', display_name='한국지역난방 중앙지사',
                                        site_type='kdhc', is_central=True, inventory_mode='shared',
                                        work_site_name='중앙지사')
            sin_p = SimpleNamespace(profile_id='sinincheon', display_name='#1~4CC 발전설비',
                                    site_type='annual_contract', is_central=False, inventory_mode='shared',
                                    work_site_name='신인천')
            smb_p = SimpleNamespace(profile_id='smb_general', display_name='중소업체 건별/일식',
                                    site_type='smb_general', is_central=False, inventory_mode='shared',
                                    work_site_name='중소업체')

            app = SimpleNamespace(
                root=root,
                db_path=str(inv_path),
                site_profile=smb_p,
                daily_usage_df=smb_daily,
                budget_df=pd.DataFrame(),
                materials_df=pd.DataFrame(),
                settings_df=pd.DataFrame(),
                vehicles=[],
            )

            def fake_data_dir(prof=None):
                pid = prof.profile_id if prof else 'smb_general'
                if pid == 'central':
                    return None
                return str(sin_dir if pid == 'sinincheon' else smb_dir)

            def fake_ops_path(prof, shared):
                if prof.profile_id == 'central':
                    return shared
                return str(sin_ops if prof.profile_id == 'sinincheon' else (smb_dir / 'Operations_Data.xlsx'))

            from site_apps.central.src.services import client_contract_store
            with patch.object(site_profile, 'list_switchable_profiles', return_value=[central_p, sin_p, smb_p]), \
                 patch.object(site_profile, 'get_profile_data_dir', side_effect=fake_data_dir), \
                 patch.object(client_contract_store, 'get_profile_data_dir', side_effect=fake_data_dir), \
                 patch.object(site_profile, 'resolve_operations_db_path', side_effect=fake_ops_path), \
                 patch.object(model.power, 'get_profile_data_dir', side_effect=fake_data_dir), \
                 patch.object(model.power, 'power_budget_scopes', return_value=['1CC', '2CC']), \
                 patch.object(model.power, 'load_inspection_scope_map', return_value={'k1': '1CC'}), \
                 patch.object(model, '_load_central_sources', return_value=({}, {})):
                reports = model.all_profiles_report(app)
                self.assertEqual([r.profile_id for r in reports], ['central', 'sinincheon', 'smb_general'])
                self.assertTrue(all(not r.error for r in reports), [r.error for r in reports])
                by_id = {r.profile_id: r for r in reports}
                self.assertEqual(by_id['central'].summary.revenue, 1000000)
                self.assertEqual(by_id['sinincheon'].summary.revenue, 500000)
                self.assertEqual(by_id['smb_general'].summary.revenue, 348000)

                win = ExecutiveDashboard(app)
                self.addCleanup(lambda: win.winfo_exists() and win.destroy())
                win.withdraw()
                # Tab 1 has 3 profiles + 1 total row = 4 rows
                site_iids = win.sites.get_children()
                self.assertEqual(len(site_iids), 4)
                # Top revenue card shows consolidated 1,848,000
                self.assertEqual(win.cards['revenue'].cget('text'), '1,848,000')
                # Default detail tab shows active profile (smb_general -> 나라삼양감속기 + total)
                self.assertEqual(win.detail.item(win.detail.get_children()[0], 'values')[0], '나라삼양감속기')
                # Clicking Sinincheon row updates detail tab to 1CC / 2CC
                sin_iid = next(iid for iid, pid in win._row_to_profile.items() if pid == 'sinincheon')
                win.sites.selection_set(sin_iid)
                win._on_site_selected()
                detail_names = [win.detail.item(i, 'values')[0] for i in win.detail.get_children()]
                self.assertIn('1CC', detail_names)

    def test_sinincheon_auto_estimates_when_budget_unsaved(self):
        from unittest.mock import patch
        sin_p = SimpleNamespace(
            profile_id='sinincheon', display_name='#1~4CC 발전설비',
            site_type='annual_contract', is_central=False, inventory_mode='shared',
            work_site_name='신인천',
        )
        daily_df = pd.DataFrame([{
            'Date': '2026-12-02', 'Site': '신인천', '검사방법': 'MT',
            'ClientRequestID': model.power.PREFIX + 's1',
            '검사비': 351642, '단가': 76444,
            'User': '부장 곽상돈', 'WorkTime': '09:00~23:00',
            'User2': '차장 권인경', 'WorkTime2': '09:00~23:00',
            '차량번호': '95가0175 (스타렉스)',
        }])
        budgets = {}
        with patch.object(model.power, 'load_inspection_scope_map', return_value={'s1': '1CC'}):
            notes = model._fill_estimated_power_budgets(
                sin_p, daily_df, budgets, ['1CC', '2CC'], {'s1': '1CC'},
            )
        self.assertTrue(notes)
        self.assertIn('1CC', budgets)
        self.assertEqual(budgets['1CC'][0], 351642)
        self.assertIsNotNone(budgets['1CC'][1])
        self.assertGreater(budgets['1CC'][1], 0)
