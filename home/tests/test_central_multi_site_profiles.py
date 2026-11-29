"""Tests for multi-site / annual-contract / SMB profiles & shared-inventory isolation."""
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src import data_sync
from site_apps.central.src import site_profile
from site_apps.central.src.services.smb_statement_exporter import (
    build_statement_rows,
    export_smb_statement_excel,
)


class CentralMultiSiteProfileTests(unittest.TestCase):
    def setUp(self):
        self._prev_env = os.environ.get(site_profile.PROFILE_ENV_VAR)

    def tearDown(self):
        if self._prev_env is None:
            os.environ.pop(site_profile.PROFILE_ENV_VAR, None)
        else:
            os.environ[site_profile.PROFILE_ENV_VAR] = self._prev_env

    def test_builtin_profiles_discoverable_and_central_is_first(self):
        profiles = site_profile.list_site_profiles()
        ids = [p.profile_id for p in profiles]
        self.assertGreaterEqual(len(profiles), 3)
        self.assertEqual(ids[0], "central")
        self.assertIn("annual_contract", ids)
        self.assertIn("smb_general", ids)

        central = site_profile.load_site_profile("central")
        self.assertTrue(central.is_central)
        self.assertTrue(central.enable_hot_tapping)
        self.assertEqual(central.enabled_tabs, site_profile.CENTRAL_DEFAULT_TAB_KEYS)

        annual = site_profile.load_site_profile("annual_contract")
        self.assertEqual(annual.site_type, "annual_contract")
        self.assertEqual(annual.inventory_mode, "shared")
        self.assertFalse(annual.enable_hot_tapping)
        self.assertTrue(annual.is_tab_enabled("ndt_billing"))

        smb = site_profile.load_site_profile("smb_general")
        self.assertEqual(smb.site_type, "smb_general")
        self.assertEqual(smb.inventory_mode, "shared")
        self.assertTrue(smb.is_tab_enabled("work_log"))
        self.assertFalse(smb.is_tab_enabled("ndt_billing"))
        self.assertTrue(smb.is_tab_enabled("daily_usage"))
        self.assertTrue(smb.is_tab_enabled("monthly"))
        self.assertTrue(smb.is_tab_enabled("ndt_report"))

    def test_shared_inventory_with_isolated_operational_data(self):
        shared_db = r"C:\shared\Material_Inventory.xlsx"
        default_cfg = r"C:\central\Material_Manager_Config.json"
        default_billing = r"C:\central\config.json"

        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                smb = site_profile.create_site_profile(
                    "client_alpha",
                    "알파기계 건별",
                    site_type="smb_general",
                    inventory_mode="shared",
                    companies=["알파기계"],
                )
                iso = site_profile.create_site_profile(
                    "branch_isolated",
                    "독립재고 지사",
                    site_type="annual_contract",
                    inventory_mode="isolated",
                )
                central = site_profile.load_site_profile("central")

                # Shared profiles reuse the single company inventory DB
                self.assertEqual(site_profile.resolve_inventory_path(central, shared_db), shared_db)
                self.assertEqual(site_profile.resolve_inventory_path(smb, shared_db), shared_db)

                # Isolated profile gets its own inventory file inside profiles/<id>/data
                iso_db = site_profile.resolve_inventory_path(iso, shared_db)
                self.assertNotEqual(iso_db, shared_db)
                self.assertTrue(iso_db.endswith(os.path.join("branch_isolated", "data", "Material_Inventory.xlsx")))

                # Operational configs & history are isolated per non-central profile
                self.assertEqual(site_profile.resolve_config_path(central, default_cfg), default_cfg)
                smb_cfg = site_profile.resolve_config_path(smb, default_cfg)
                self.assertNotEqual(smb_cfg, default_cfg)
                self.assertIn("client_alpha", smb_cfg)

                smb_bill = site_profile.resolve_billing_config_path(smb, default_billing)
                self.assertNotEqual(smb_bill, default_billing)
                self.assertIn("client_alpha", smb_bill)

                # data_sync.get_history_path() follows active non-central profile
                site_profile.set_active_profile_id("client_alpha")
                hist_path = data_sync.get_history_path()
                photos_dir = data_sync.get_process_photos_dir()
                self.assertTrue(hist_path.endswith(os.path.join("client_alpha", "data", "daily_work_history.json")))
                self.assertTrue(photos_dir.endswith(os.path.join("client_alpha", "data", "process_photos")))

    def test_smb_statement_exporter_calculates_totals_and_writes_xlsx(self):
        df = pd.DataFrame(
            [
                {
                    "Date": "2026-11-05",
                    "Site": "A공장 배관",
                    "업체명": "알파기계",
                    "검사방법": "RT",
                    "검사품명": "SUS 100A",
                    "검사량": 10,
                    "단가": 25000,
                    "출장비": 50000,
                    "일식": 0,
                    "검사비": 0,
                    "Note": "1차 촬영",
                },
                {
                    "Date": "2026-11-12",
                    "Site": "A공장 배관",
                    "업체명": "알파기계",
                    "검사방법": "MT",
                    "검사품명": "탱크 용접부",
                    "검사량": 1,
                    "단가": 0,
                    "출장비": 0,
                    "일식": 400000,
                    "검사비": 0,
                    "Note": "일식 정산",
                },
                {
                    "Date": "2026-10-20",
                    "Site": "B공장",
                    "업체명": "베타산업",
                    "검사방법": "PT",
                    "검사품명": "노즐",
                    "검사량": 5,
                    "단가": 10000,
                    "출장비": 0,
                    "일식": 0,
                    "검사비": 0,
                    "Note": "전월 기록",
                },
            ]
        )

        # Row 1: 10*25,000 + 50,000 = 300,000 | Row 2: 400,000 -> Total 700,000, VAT 70,000, Grand 770,000
        summary = build_statement_rows(df, year=2026, month=11, site="A공장 배관")
        self.assertEqual(len(summary["rows"]), 2)
        self.assertEqual(summary["supply_total"], 700000)
        self.assertEqual(summary["vat_total"], 70000)
        self.assertEqual(summary["grand_total"], 770000)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = os.path.join(tmp, "statement_2026_11.xlsx")
            exported = export_smb_statement_excel(
                df,
                out_path,
                year=2026,
                month=11,
                site="A공장 배관",
                company="알파기계",
                profile_name="중소업체 건별/일식",
            )
            self.assertEqual(exported["grand_total"], 770000)
            self.assertTrue(os.path.isfile(out_path))

            wb = openpyxl.load_workbook(out_path)
            ws = wb["거래명세서"]
            self.assertEqual(ws["B5"].value, 700000)
            self.assertEqual(ws["E5"].value, 70000)
            self.assertEqual(ws["H5"].value, 770000)
            self.assertEqual(ws["A8"].value, "2026-11-05")
            self.assertEqual(ws["J8"].value, 300000)
            self.assertEqual(ws["J9"].value, 400000)
            self.assertEqual(ws["J10"].value, 700000)

    def test_ndt_history_import_resolves_active_multi_site_profile(self):
        import json
        from site_apps.central.src.reports import ndt_history_import

        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile(
                    "smb_report_test",
                    "테스트 건별업체",
                    site_type="smb_general",
                    inventory_mode="shared",
                )
                site_profile.set_active_profile_id("smb_report_test")
                hist_file = Path(site_profile.get_profile_data_dir(prof)) / "daily_work_history.json"
                hist_file.parent.mkdir(parents=True, exist_ok=True)
                hist_file.write_text(
                    json.dumps(
                        {
                            "2026-11-28": {
                                "현장명": "A공장",
                                "ndt_results": [
                                    {
                                        "업체": "테스트 건별업체",
                                        "검사방법": "MT",
                                        "라인번호": "L-101",
                                        "Joint No.": "J-01",
                                        "구간": "S1",
                                        "결과": "합격",
                                        "MT": "2",
                                    }
                                ],
                            }
                        },
                        ensure_ascii=False,
                    ),
                    encoding="utf-8",
                )

                sites = ndt_history_import.get_available_sites()
                self.assertEqual(sites[0], "[현재 프로필] 테스트 건별업체")
                resolved = ndt_history_import.history_path(sites[0])
                self.assertEqual(resolved, hist_file)

                rows = ndt_history_import.read_results(sites[0], "MT")
                self.assertEqual(len(rows), 1)
                self.assertEqual(rows[0]["라인번호"], "L-101")
                self.assertEqual(rows[0]["Joint No."], "J-01")
                self.assertEqual(rows[0]["_source_site"], sites[0])

    def test_shared_inventory_isolates_daily_usage_and_preserves_central_sheets(self):
        from types import SimpleNamespace
        from site_apps.central.src.services.data_loader import load_data_impl, save_data_impl

        with tempfile.TemporaryDirectory() as tmp:
            shared_db = os.path.join(tmp, "Material_Inventory.xlsx")
            with pd.ExcelWriter(shared_db, engine="openpyxl") as writer:
                pd.DataFrame(
                    [{"MaterialID": 1, "품목명": "필름", "모델명": "MX125", "수량": 100.0, "Active": 1}]
                ).to_excel(writer, sheet_name="Materials", index=False)
                pd.DataFrame(
                    [{"Date": "2026-11-01", "MaterialID": 1, "Site": "중앙지사", "Type": "IN", "Quantity": 100.0, "Note": "", "User": "", "차량번호": "", "주행거리": "", "차량점검": "", "차량비고": ""}]
                ).to_excel(writer, sheet_name="Transactions", index=False)
                pd.DataFrame(
                    [{"Date": "2026-11-25", "Site": "열수송관", "업체명": "다림건설(주)", "MaterialID": 1, "Usage": 5.0, "Note": "", "EntryTime": "2026-11-25 09:00:00"}]
                ).to_excel(writer, sheet_name="DailyUsage", index=False)
                pd.DataFrame(
                    [{"MaterialID": 1, "Year": 2026, "Month": 11, "Site": "열수송관", "Usage": 5.0, "Note": "", "EntryDate": "2026-11-25"}]
                ).to_excel(writer, sheet_name="MonthlyUsage", index=False)
                pd.DataFrame(
                    [{"Site": "중앙지사", "Period": "2026", "Revenue": 1000000.0}]
                ).to_excel(writer, sheet_name="Budget", index=False)
                pd.DataFrame(
                    [{"Category": "Labor", "Name": "부장", "Spec": "", "Unit": "", "Rate": 55250000}]
                ).to_excel(writer, sheet_name="Settings", index=False)

            with patch.object(site_profile, "get_profiles_root", return_value=os.path.join(tmp, "profiles")):
                smb = site_profile.create_site_profile(
                    "smb_iso_ops", "중소업체 테스트", site_type="smb_general", inventory_mode="shared"
                )
                ops_path = site_profile.resolve_operations_db_path(smb, shared_db)
                self.assertTrue(ops_path.endswith(os.path.join("smb_iso_ops", "data", "Operations_Data.xlsx")))

                def make_host(profile):
                    host = SimpleNamespace(
                        site_profile=profile,
                        db_path=shared_db,
                        bundle_dir=tmp,
                        config_path=os.path.join(tmp, "cfg.json"),
                        _sync_dataframe_schema=lambda df, _name: df,
                        extract_sn_from_model=lambda m, s: (m, s),
                        refresh_inquiry_filters=lambda: None,
                        show_error_dialog=lambda title, msg: (_ for _ in ()).throw(AssertionError(f"{title}: {msg}")),
                    )
                    host.save_data = lambda: save_data_impl(host)
                    return host

                # 1. Loading SMB profile shares Materials(100) but sees ZERO central DailyUsage/Budget
                smb_host = make_host(smb)
                load_data_impl(smb_host)
                self.assertEqual(float(smb_host.materials_df.loc[0, "수량"]), 100.0)
                self.assertTrue(smb_host.daily_usage_df.empty)
                self.assertTrue(smb_host.budget_df.empty)

                # 2. Saving SMB DailyUsage writes Operations_Data.xlsx without touching central DailyUsage
                smb_host.daily_usage_df = pd.DataFrame(
                    [{"Date": "2026-11-28", "Site": "알파공장", "업체명": "알파기계", "MaterialID": 1, "Usage": 2.0, "Note": "", "EntryTime": "2026-11-28 10:00:00"}]
                )
                self.assertTrue(save_data_impl(smb_host))
                self.assertTrue(os.path.isfile(ops_path))

                # 3. Updating shared stock in SMB updates Materials in shared_db while preserving central DailyUsage
                smb_host.materials_df.loc[0, "수량"] = 90.0
                self.assertTrue(save_data_impl(smb_host))

                # 4. Reload SMB -> sees 알파기계 + shared stock 90
                smb_reload = make_host(smb)
                load_data_impl(smb_reload)
                self.assertEqual(float(smb_reload.materials_df.loc[0, "수량"]), 90.0)
                self.assertEqual(list(smb_reload.daily_usage_df["업체명"]), ["알파기계"])

                # 5. Reload Central -> still sees 다림건설(주) intact + shared stock 90
                central = site_profile.load_site_profile("central")
                central_host = make_host(central)
                load_data_impl(central_host)
                self.assertEqual(float(central_host.materials_df.loc[0, "수량"]), 90.0)
                self.assertEqual(list(central_host.daily_usage_df["업체명"]), ["다림건설(주)"])


if __name__ == "__main__":
    unittest.main()

