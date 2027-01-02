"""Tests for NDT-Pro multi-site app stages 1-4:
1. Dedicated brand & launcher title formatting
2. Client & Contract master atomic persistence
3. Flexible contract billing calculator & 2-sheet Excel export
4. Per-client report/photo template library with default fallback
5. ClientContractTab UI instantiation & refresh
"""
import os
from pathlib import Path
import sys
import tempfile
import tkinter as tk
import unittest
from unittest.mock import patch

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src import site_profile
from site_apps.central.src.multi_app_launcher import APP_BRAND_NAME, format_window_title
from site_apps.central.src.services.client_contract_store import (
    delete_client,
    delete_contract,
    get_client_by_id,
    get_contract_by_id,
    load_client_contract_store,
    upsert_client,
    upsert_contract,
)
from site_apps.central.src.services.flexible_billing_service import (
    calculate_flexible_billing,
    export_flexible_billing_excel,
)
from site_apps.central.src.services.template_library import (
    DEFAULT_CLIENT_KEY,
    list_templates,
    register_template,
    remove_template,
    resolve_template,
)
from site_apps.central.src.views.client_contract_tab import ClientContractTab


class MultiNDTAppFeaturesTests(unittest.TestCase):
    def test_smb_history_column_header_uses_defined_profile_flag(self):
        source = (
            Path(__file__).resolve().parents[1]
            / "src/site_apps/central/src/views/daily_usage_view.py"
        ).read_text(encoding="utf-8")

        self.assertIn("if is_smb_history and col == '업체명':", source)
        self.assertNotIn("if smb_history and col == '업체명':", source)

    def test_brand_window_title_and_clients_tab_enablement(self):
        central = site_profile.load_site_profile("central")
        smb = site_profile.load_site_profile("smb_general")
        annual = site_profile.load_site_profile("annual_contract")

        self.assertEqual(format_window_title(central), "자재 및 소모품 관리 시스템 (Material Manager)")
        self.assertIn(APP_BRAND_NAME, format_window_title(smb))
        self.assertIn("공용재고", format_window_title(smb))
        self.assertEqual(format_window_title(smb).count("(공용재고)"), 1)
        self.assertTrue(smb.is_tab_enabled("work_log"))
        self.assertTrue(smb.is_tab_enabled("clients_contracts"))
        self.assertTrue(annual.is_tab_enabled("clients_contracts"))
        self.assertFalse(central.is_tab_enabled("clients_contracts"))

    def test_client_contract_crud_and_cascade_delete(self):
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile(
                    "smb_test", "테스트 중소업체", site_type="smb_general", inventory_mode="shared"
                )
                client = upsert_client(
                    {
                        "name": "한빛기계(주)",
                        "biz_no": "123-45-67890",
                        "ceo": "김대표",
                        "contact_name": "이과장",
                        "contact_phone": "010-1111-2222",
                        "payment_terms": "월말 마감 익월 10일",
                    },
                    profile=prof,
                )
                self.assertEqual(get_client_by_id(client["client_id"], profile=prof)["name"], "한빛기계(주)")

                contract = upsert_contract(
                    {
                        "client_id": client["client_id"],
                        "contract_name": "2026 연간 비파괴검사 단가계약",
                        "contract_type": "annual_unit",
                        "start_date": "2026-01-01",
                        "end_date": "2026-12-31",
                        "budget_amount": 50000000,
                        "default_trip_fee": 50000,
                        "rate_items": [
                            {"code": "RT-100", "name": "배관 RT 100A", "method": "RT", "spec": "100A", "unit": "매", "unit_price": 25000, "contract_qty": 200},
                            {"code": "MT-GEN", "name": "자분탐상", "method": "MT", "spec": "일반", "unit": "m", "unit_price": 30000, "contract_qty": 100},
                        ],
                    },
                    profile=prof,
                )
                loaded = get_contract_by_id(contract["contract_id"], profile=prof)
                self.assertEqual(len(loaded["rate_items"]), 2)
                self.assertEqual(loaded["rate_items"][0]["unit_price"], 25000)

                # Deleting contract works
                self.assertTrue(delete_contract(contract["contract_id"], profile=prof))
                self.assertIsNone(get_contract_by_id(contract["contract_id"], profile=prof))

                # Re-add contract and verify cascade delete with client
                upsert_contract(
                    {"client_id": client["client_id"], "contract_name": "건별 계약", "contract_type": "per_job"},
                    profile=prof,
                )
                self.assertTrue(delete_client(client["client_id"], profile=prof))
                store = load_client_contract_store(prof)
                self.assertEqual(store["clients"], [])
                self.assertEqual(store["contracts"], [])

    def test_flexible_billing_calculation_and_excel_export(self):
        client = {
            "name": "성진플랜트",
            "biz_no": "222-33-44444",
            "ceo": "박대표",
            "contact_name": "최대리",
            "contact_phone": "010-9999-8888",
            "payment_terms": "익월 15일 현금",
        }
        contract = {
            "contract_name": "2026 플랜트 연간계약",
            "start_date": "2026-01-01",
            "end_date": "2026-12-31",
            "budget_amount": 30000000,
            "rate_items": [
                {"code": "RT-01", "name": "RT 촬영", "method": "RT", "spec": "100A", "unit": "매", "unit_price": 20000, "contract_qty": 100},
                {"code": "PT-01", "name": "PT 검사", "method": "PT", "spec": "일반", "unit": "m", "unit_price": 15000, "contract_qty": 50},
            ],
        }
        usage = [
            {"code": "RT-01", "qty": 30, "trip_fee": 50000},     # 600,000 + 50,000 = 650,000
            {"code": "PT-01", "qty": 10},                         # 150,000
            {"name": "긴급 야간 출동 일식", "qty": 0, "lump_sum": 200000},  # 200,000
        ]
        res = calculate_flexible_billing(contract, usage, prev_cum_by_code={"RT-01": 20})
        self.assertEqual(res["supply_total"], 1000000)
        self.assertEqual(res["vat_total"], 100000)
        self.assertEqual(res["grand_total"], 1100000)

        rt_line = res["lines"][0]
        self.assertEqual(rt_line["prev_qty"], 20.0)
        self.assertEqual(rt_line["curr_qty"], 30.0)
        self.assertEqual(rt_line["total_qty"], 50.0)
        self.assertEqual(rt_line["remain_qty"], 50.0)
        self.assertEqual(rt_line["progress_pct"], 50.0)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = os.path.join(tmp, "flexible_billing.xlsx")
            export_flexible_billing_excel(contract, client, res, out_path, period_label="2026-11", round_no=3)
            self.assertTrue(os.path.isfile(out_path))

            wb = openpyxl.load_workbook(out_path)
            self.assertEqual(wb.sheetnames, ["청구서(요약)", "기성·거래내역"])
            ws_sum = wb["청구서(요약)"]
            self.assertEqual(ws_sum["B3"].value, "성진플랜트")
            self.assertEqual(ws_sum["D10"].value, 1000000)
            self.assertEqual(ws_sum["D11"].value, 100000)
            self.assertEqual(ws_sum["D12"].value, 1100000)

            ws_det = wb["기성·거래내역"]
            self.assertEqual(ws_det["A2"].value, "RT-01")
            self.assertEqual(ws_det["L2"].value, 50.0)
            self.assertEqual(ws_det["P2"].value, 650000)
            self.assertEqual(ws_det["P5"].value, 1000000)

    def test_template_library_register_copy_resolve_fallback_and_remove(self):
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile("tpl_test", "템플릿 테스트", site_type="smb_general")
                src_default = os.path.join(tmp, "std_rt.xlsx")
                src_client = os.path.join(tmp, "alpha_rt.xlsx")
                openpyxl.Workbook().save(src_default)
                openpyxl.Workbook().save(src_client)

                register_template(src_default, "RT", client_id=DEFAULT_CLIENT_KEY, description="기본 RT", profile=prof)
                register_template(src_client, "RT", client_id="CLI-ALPHA", description="알파 전용 RT", profile=prof)

                # Client-specific resolves first
                resolved_alpha = resolve_template("RT", client_id="CLI-ALPHA", profile=prof)
                self.assertIsNotNone(resolved_alpha)
                self.assertEqual(resolved_alpha["client_id"], "CLI-ALPHA")
                self.assertTrue(os.path.isfile(resolved_alpha["path"]))

                # Unknown client falls back to default
                resolved_beta = resolve_template("RT", client_id="CLI-BETA", profile=prof)
                self.assertIsNotNone(resolved_beta)
                self.assertEqual(resolved_beta["client_id"], DEFAULT_CLIENT_KEY)

                self.assertEqual(len(list_templates(profile=prof)), 2)
                self.assertTrue(remove_template("RT", client_id="CLI-ALPHA", profile=prof))
                self.assertEqual(resolve_template("RT", client_id="CLI-ALPHA", profile=prof)["client_id"], DEFAULT_CLIENT_KEY)

                ks = register_template(src_default, "MT", code="KS", profile=prof)
                asme = register_template(src_default, "MT", code="ASME", profile=prof)
                custom = register_template(src_client, "MT", code="ASME", client_id="CLI-ALPHA", profile=prof)
                self.assertNotEqual(ks["path"], asme["path"])
                self.assertEqual(resolve_template("MT", code="KS", client_id="CLI-ALPHA", profile=prof), ks)
                self.assertEqual(resolve_template("MT", code="ASME", client_id="CLI-ALPHA", profile=prof), custom)
                self.assertIsNone(resolve_template("MT", code="JIS", profile=prof))
                self.assertIsNone(resolve_template("RT", code="KS", profile=prof))
                self.assertTrue(remove_template("MT", code="ASME", client_id="CLI-ALPHA", profile=prof))
                self.assertEqual(resolve_template("MT", code="ASME", client_id="CLI-ALPHA", profile=prof), asme)

    def test_smb_report_continues_results_without_dropping_rows(self):
        from site_apps.central.src.services.smb_template_filler import fill_smb_label_template

        with tempfile.TemporaryDirectory() as tmp:
            template = os.path.join(tmp, "template.xlsx")
            output = os.path.join(tmp, "report.xlsx")
            workbook = openpyxl.Workbook()
            cover = workbook.active
            cover.title = "갑지"
            cover.append(["Page", 1, "of", 2])
            cover["F1"] = "Customer"
            cover.append(["Identification No.", "Acc", "Rej", "Interpretation"])
            cover["A11"] = "Sketch"
            cover.print_area = "A1:D11"
            photos = workbook.create_sheet("사진 을지")
            photos.append(["Page", 2, "of", 2])
            photos["F1"] = "Customer"
            workbook.save(template)
            workbook.close()

            identifiers = [f"ITEM-{index}" for index in range(19)]
            fill_smb_label_template(
                template, output, meta={"customer": "발주처 검증값"},
                rows=[{"Joint": value} for value in identifiers],
            )
            report = openpyxl.load_workbook(output)
            try:
                self.assertEqual(report.sheetnames, ["갑지", "결과 계속지 2", "결과 계속지 3", "사진 을지"])
                actual = [
                    cell.value for sheet in report.worksheets for row in sheet.iter_rows()
                    for cell in row if cell.value in identifiers
                ]
                self.assertEqual(actual, identifiers)
                for number, sheet in enumerate(report.worksheets, 1):
                    self.assertEqual((sheet["B1"].value, sheet["D1"].value), (number, 4))
                    self.assertEqual(sheet["G1"].value, "발주처 검증값")
            finally:
                report.close()

    def test_smb_report_uses_result_continuation_and_numbers_only_used_pages(self):
        from site_apps.central.src.services.smb_template_filler import fill_smb_label_template

        with tempfile.TemporaryDirectory() as tmp:
            template = os.path.join(tmp, "template.xlsx")
            output = os.path.join(tmp, "report.xlsx")
            workbook = openpyxl.Workbook()
            cover = workbook.active
            cover.title = "갑지"
            continuation = workbook.create_sheet("MT을")
            for sheet, footer in ((cover, 11), (continuation, 33)):
                sheet.append(["Page", 1, "of", 2])
                sheet.append(["Identification No.", "Acc", "Rej", "Interpretation"])
                sheet.cell(footer, 1, "Sketch")
                sheet.print_area = f"A1:D{footer}"
            workbook.save(template)
            workbook.close()

            for count, capacities in ((8, [8]), (9, [8, 1]), (39, [8, 30, 1])):
                with self.subTest(count=count):
                    fill_smb_label_template(
                        template, output, meta={},
                        rows=[{"Joint": f"ITEM-{index}"} for index in range(count)],
                    )
                    report = openpyxl.load_workbook(output)
                    try:
                        self.assertEqual(len(report.worksheets), len(capacities))
                        offset = 0
                        for number, (sheet, capacity) in enumerate(zip(report.worksheets, capacities), 1):
                            self.assertEqual((sheet["B1"].value, sheet["D1"].value), (number, len(capacities)))
                            self.assertEqual(
                                [sheet.cell(row, 1).value for row in range(3, 3 + capacity)],
                                [f"ITEM-{index}" for index in range(offset, offset + capacity)],
                            )
                            if number > 1:
                                self.assertTrue(sheet.print_area.endswith("!$A$1:$D$33"))
                            offset += capacity
                    finally:
                        report.close()

    def test_ut_report_uses_saved_ut_rows_and_registered_layout(self):
        import json
        from pathlib import Path
        from site_apps.central.src.reports.ndt_history_import import read_results
        from site_apps.central.src.services.ut_report_service import make_ut_template, prepare_ut_history_report, write_ut_report

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            history = folder / "history.json"
            history.write_text(json.dumps({"2026-11-29": {"ndt_results": [
                {"검사방법": "MT", "Joint No.": "MT-01"},
                {"검사방법": "UT", "업체": "펌프사", "품명": "SHAFT", "Joint No.": "UT-01",
                 "재질": "SCM415", "관경": "Ø50×458L", "수량": "6", "규격": "KS D 0248", "결과": "불합격"},
            ]}}, ensure_ascii=False), encoding="utf-8")
            with patch("site_apps.central.src.reports.ndt_history_import.history_path", return_value=history):
                selected = read_results("검증", "UT")
            self.assertEqual([row["Joint No."] for row in selected], ["UT-01"])
            report = prepare_ut_history_report(selected, {}, {"발주처": "시험 발주처", "보고서 번호": "UT-TEST"})
            self.assertEqual(report["code"], "KS")
            template = folder / "UT-KS.xlsx"
            output = folder / "report.xlsx"
            make_ut_template(template, "KS")
            write_ut_report(template, output, report)
            w = openpyxl.load_workbook(output)
            try:
                self.assertEqual(w["UT 갑지"]["B3"].value, "시험 발주처")
                self.assertEqual(w["UT 을지"]["B3"].value, "시험 발주처")
                self.assertEqual(
                    (w["UT 을지"]["A5"].value, w["UT 을지"]["C5"].value, w["UT 을지"]["K5"].value),
                    ("UT-01", "V", "Ø50×458L / 6EA"),
                )
            finally:
                w.close()

    def test_smb_mt_exports_entered_equipment_and_checkbox_states(self):
        from site_apps.central.src.services.smb_template_filler import (
            fill_smb_label_template, mt_condition_fields, mt_reference_conditions, smb_report_context,
        )

        with tempfile.TemporaryDirectory() as tmp:
            template = os.path.join(tmp, "template.xlsx")
            output = os.path.join(tmp, "Inspection Company", "Client A", "actual-report.xlsx")
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet["A1"] = "REPORT OF MAGNETIC PARTICLE EXAMINATION"
            sheet["B29"] = "U-JOINT (2-3)"
            for coordinate, value in {
                "B13": "Maker", "B14": "Model", "B15": "Sr. No.",
                "J10": "Surface condition",
                "J14": "□", "K14": "Wet", "M14": "■", "N14": "Dry",
                "L16": "Black light", "L17": "Maker", "L18": "Model", "L19": "Intensity",
                "U19": "□", "V19": "㎼/㎠",
                "B20": "Surface temp.", "G20": "Magnetization Spacing",
                "J23": "Lifting power", "J25": "Light Intensity",
                "N20": "Magnetizing Current", "N24": "kg",
                "N26": "lx",
                "Q26": "□ A형  □ B형",
            }.items():
                sheet[coordinate] = value
            workbook.save(template)
            checks, equipment = mt_condition_fields(sheet)
            workbook.close()

            fill_smb_label_template(
                template, output, meta={}, rows=[],
                mt_conditions=(
                    {("J14", 0): True, ("M14", 0): False, ("Q26", 1): True, ("U19", 0): True},
                    {
                        "D13": "Maker A", "D14": "Model B", "D15": "001",
                        "O17": "NAWOO", "O18": "UV-LED 2P/SPR", "O19": "Min. 1100",
                        "B21": "14", "G21": "3 ~ 6", "J24": "4.5", "J26": "20",
                        "N26": "㏓ 이하",
                        "N21": "2.4", "N24": "lb",
                        "J11": "AS WELDED",
                    },
                ),
            )
            report = openpyxl.load_workbook(output)
            try:
                self.assertEqual(
                    [report.active[cell].value for cell in ("J14", "M14", "Q26", "D13", "D14", "D15")],
                    ["■", "□", "□ A형  ■ B형", "Maker A", "Model B", "001"],
                )
            finally:
                report.close()
            context = smb_report_context(
                [{"Company": "Client A", "Joint": "U-JOINT(2-3)", "Code": "KS D 0213"}],
                "MT", {"source_roots": [tmp]},
            )
            states, values = mt_reference_conditions(context["mt_reference"], checks, equipment)
            self.assertTrue(states["J14", 0])
            self.assertFalse(states["M14", 0])
            self.assertTrue(states["Q26", 1])
            self.assertTrue(states["U19", 0])
            self.assertEqual(values["D15"], "001")
            self.assertEqual([values[key] for key in ("O17", "O18", "O19")], ["NAWOO", "UV-LED 2P/SPR", "Min. 1100"])
            self.assertEqual([values[key] for key in ("B21", "G21", "J24", "J26")], ["14", "3 ~ 6", "4.5", "20"])
            self.assertEqual(values["N26"], "㏓ 이하")
            self.assertEqual((values["N21"], values["N24"]), ("2.4", "lb"))
            self.assertEqual(values["J11"], "AS WELDED")

            other = openpyxl.load_workbook(output)
            try:
                other.active["D15"] = "002"
                other.save(os.path.join(os.path.dirname(output), "different-report.xlsx"))
            finally:
                other.close()
            reference = (
                {"client": "Client A", "latest_report_no": "ACTUAL-REPORT"},
                [tmp], ["U-JOINT(2-3)"],
            )
            _, values = mt_reference_conditions(reference, checks, equipment)
            self.assertEqual(values["D15"], "001")

            legacy_path = os.path.join(tmp, "legacy-report.xls")
            with open(legacy_path, "wb"):
                pass
            from shutil import copyfile

            with patch("site_apps.central.src.services.report_catalog_service._xlrd", None), patch(
                "site_apps.central.src.services.template_library.convert_xls_to_xlsx",
                side_effect=lambda source, target: copyfile(output, target),
            ):
                legacy_reference = ({"latest_report_path": legacy_path}, [], ["U-JOINT(2-3)"])
                _, values = mt_reference_conditions(legacy_reference, checks, equipment)
            self.assertEqual(values["D15"], "001")

    def test_client_contract_tab_ui_renders_clients_and_contracts(self):
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile("ui_test", "UI 테스트", site_type="smb_general")
                cli = upsert_client({"name": "UI거래처", "biz_no": "111-22-33333"}, profile=prof)
                upsert_contract(
                    {"client_id": cli["client_id"], "contract_name": "UI계약", "budget_amount": 1000000},
                    profile=prof,
                )
                other = upsert_client({"name": "다른 거래처"}, profile=prof)
                upsert_contract(
                    {"client_id": other["client_id"], "contract_name": "다른 계약", "budget_amount": 2000000},
                    profile=prof,
                )
                root = tk.Tk()
                root.withdraw()
                try:
                    class DummyApp:
                        site_profile = prof
                        companies = []
                    tab = ClientContractTab(root, main_app=DummyApp())
                    tab.actual_only.set(False)
                    tab.refresh_actual_usage(warn=False)
                    self.assertEqual(len(tab.client_tree.get_children()), 2)
                    self.assertEqual(len(tab.contract_tree.get_children()), 2)

                    tab.client_tree.selection_set(cli["client_id"])
                    tab._on_client_select()
                    self.assertEqual(len(tab.contract_tree.get_children()), 1)

                    tab._show_all_contracts()
                    self.assertFalse(tab.client_tree.selection())
                    self.assertEqual(len(tab.contract_tree.get_children()), 2)
                finally:
                    root.destroy()

    def test_report_catalog_scanner_reads_ledgers_and_imports_clients(self):
        from site_apps.central.src.services.report_catalog_service import (
            import_catalog_clients_to_store,
            load_report_catalog,
            save_report_catalog,
            scan_report_archive,
            search_catalog_items,
        )

        with tempfile.TemporaryDirectory() as tmp:
            archive = Path(tmp) / "1.5 2025 성적서"
            (archive / "※ 성적서 작성시 서명 스캔본 사용금지 ※").mkdir(parents=True)
            (archive / "＊성적서 양식").mkdir(parents=True)
            wb_tpl = openpyxl.Workbook()
            wb_tpl.active["A1"] = "MT"
            wb_tpl.save(archive / "＊성적서 양식" / "MT.xlsx")

            cli_dir = archive / "서울검사" / "JST"
            cli_dir.mkdir(parents=True)
            wb_led = openpyxl.Workbook()
            ws = wb_led.active
            ws.append(["2025 제이에스티 시험성적서 발행대장"])
            ws.append([])
            ws.append(["일련번호", "발 행 일 자", "발 행 번 호", "발주처", "공사명 / 품 명", "의 뢰 자", "발 급 자", "재발행", "", "비고"])
            ws.append([1, "2025-06-27", "SIS/GI-JST-MT-TNTFIFLES001", "한테크", "N/A / WORM SHAFT", "이태호차장", "이은수", "", "", "KS"])
            wb_led.save(cli_dir / "2025 제이에스티 성적서 발행대장.xlsx")

            wb_rep = openpyxl.Workbook()
            ws_r = wb_rep.active
            ws_r["B8"] = "Project Name 공사명"
            ws_r["C8"] = "JST 프로젝트"
            ws_r["J8"] = "Item Name 품명"
            ws_r["K8"] = "WORM SHAFT"
            ws_r["B10"] = "Material 재질"
            ws_r["C10"] = "SCM440"
            ws_r["E10"] = "Thickness 두께"
            ws_r["F10"] = "25mm"
            wb_rep.save(cli_dir / "SIS_JST_MT_001.xlsx")

            catalog = scan_report_archive(str(archive), max_reports_per_client=2)
            self.assertEqual(catalog["stats"]["client_count"], 1)
            self.assertEqual(catalog["stats"]["ledger_count"], 1)
            self.assertEqual(len(catalog["templates"]), 1)
            self.assertEqual(catalog["clients"][0]["corp"], "서울검사")
            self.assertEqual(catalog["clients"][0]["name"], "JST")
            self.assertIn("이태호차장", catalog["clients"][0]["requesters"])

            found = search_catalog_items(catalog, query="WORM SHAFT", method="MT")
            self.assertGreaterEqual(len(found), 1)
            self.assertTrue(any(it.get("material") == "SCM440" for it in found))

            with patch.object(site_profile, "get_profiles_root", return_value=os.path.join(tmp, "profiles")):
                prof = site_profile.create_site_profile("smb_cat", "카탈로그 테스트", site_type="smb_general")
                save_report_catalog(catalog, prof)
                reloaded = load_report_catalog(prof)
                self.assertEqual(reloaded["stats"]["client_count"], 1)

                res1 = import_catalog_clients_to_store(reloaded, profile=prof)
                self.assertEqual(res1, {"added": 1, "skipped": 0})
                res2 = import_catalog_clients_to_store(reloaded, profile=prof)
                self.assertEqual(res2, {"added": 0, "skipped": 1})

    def test_merge_report_catalogs_accumulates_multiple_years(self):
        from site_apps.central.src.services.report_catalog_service import merge_report_catalogs

        cat_2024 = {
            "source_roots": [r"N:\개인\1.4 2024 성적서"],
            "templates": [{"name": "MT.xlsx", "mode": "MT", "path": r"N:\2024\MT.xlsx"}],
            "clients": [{"corp": "서울검사", "name": "경성기공", "requesters": ["고승순"], "methods": ["MT"], "standards": ["KS"], "report_prefixes": ["SISGI-KSMC-MT-"], "latest_date": "2024-11-10", "latest_report_no": "R2024", "entry_count": 5}],
            "items": [{"corp": "서울검사", "client": "경성기공", "item_name": "SPINDLE", "method": "MT", "standard": "KS", "material": "SCM440", "size": "Ø80", "ident_nos": ["YOKE-1"], "from_report": True, "latest_date": "2024-11-10", "latest_report_no": "R2024", "count": 3}],
            "stats": {"client_count": 1, "ledger_count": 1, "item_count": 1},
        }
        cat_2025 = {
            "source_roots": [r"N:\개인\1.5 2025 성적서"],
            "templates": [{"name": "PT.xlsx", "mode": "PT", "path": r"N:\2025\PT.xlsx"}],
            "clients": [
                {"corp": "서울검사", "name": "경성기공", "requesters": ["고승순"], "methods": ["UT"], "standards": ["KS"], "report_prefixes": ["SISGI-KSMC-UT-"], "latest_date": "2025-12-01", "latest_report_no": "R2025", "entry_count": 7},
                {"corp": "서울검사", "name": "에버랜드", "requesters": [], "methods": ["MT"], "standards": ["ISO"], "report_prefixes": [], "latest_date": "2025-10-28", "latest_report_no": "E2025", "entry_count": 4},
            ],
            "items": [
                {"corp": "서울검사", "client": "경성기공", "item_name": "SPINDLE", "method": "MT", "standard": "KS", "material": "", "size": "", "ident_nos": ["YOKE-2"], "from_report": True, "latest_date": "2025-12-01", "latest_report_no": "R2025", "count": 4},
                {"corp": "서울검사", "client": "에버랜드", "item_name": "롤링X트레인", "method": "MT", "standard": "ISO", "material": "", "size": "Ø35×340", "ident_nos": ["C23"], "from_report": True, "latest_date": "2025-10-28", "latest_report_no": "E2025", "count": 2},
            ],
            "stats": {"client_count": 2, "ledger_count": 2, "item_count": 2},
        }
        merged = merge_report_catalogs(cat_2024, cat_2025)
        self.assertEqual(len(merged["source_roots"]), 2)
        self.assertEqual(merged["stats"]["client_count"], 2)
        self.assertEqual(merged["stats"]["item_count"], 2)
        spindle = next(it for it in merged["items"] if it["item_name"] == "SPINDLE")
        self.assertEqual(spindle["material"], "SCM440")
        self.assertEqual(spindle["size"], "Ø80")
        self.assertEqual(spindle["ident_nos"], ["YOKE-1", "YOKE-2"])
        self.assertEqual(spindle["count"], 7)

    def test_profile_theme_colors_and_one_click_switch_menu(self):
        import tkinter as tk
        from types import SimpleNamespace
        from site_apps.central.src.app import MaterialManager
        from site_apps.central.src.multi_app_launcher import populate_profile_switch_menu

        central = site_profile.load_site_profile("central")
        sinincheon = site_profile.load_site_profile("sinincheon")
        smb = site_profile.load_site_profile("smb_general")

        # 3개 프로필 유형은 서로 다른 식별 색상을 가져야 함
        accents = {central.theme_colors()["accent"], sinincheon.theme_colors()["accent"], smb.theme_colors()["accent"]}
        bgs = {central.theme_colors()["bg"], sinincheon.theme_colors()["bg"], smb.theme_colors()["bg"]}
        self.assertEqual(len(accents), 3)
        self.assertEqual(len(bgs), 3)

        switchable = site_profile.list_switchable_profiles()
        switchable_ids = [p.profile_id for p in switchable]
        self.assertIn("central", switchable_ids)
        self.assertIn("smb_general", switchable_ids)
        self.assertNotIn("annual_contract", switchable_ids)

        root = tk.Tk()
        root.withdraw()
        try:
            chosen = []
            managed = []
            menu = tk.Menu(root, tearoff=False)
            populate_profile_switch_menu(
                menu,
                "central",
                lambda pid: chosen.append(pid),
                lambda: managed.append(True),
            )
            labels = [menu.entrycget(i, "label") for i in range(menu.index("end") + 1) if menu.type(i) != "separator"]
            self.assertTrue(any("[현재]" in lbl and "중앙지사" in lbl for lbl in labels))
            self.assertTrue(any("프로필 선택창 · 관리" in lbl for lbl in labels))

            # 원클릭 선택 동작 확인
            target_idx = next(i for i in range(menu.index("end") + 1)
                              if menu.type(i) == "radiobutton" and "중소업체" in menu.entrycget(i, "label"))
            menu.invoke(target_idx)
            self.assertEqual(chosen, ["smb_general"])

            # 상단 배너에 프로필 전환 버튼이 프로필 색상으로 부착되는지 확인
            banner = tk.Frame(root)
            host = SimpleNamespace(site_profile=sinincheon, _profile_banner_inner=banner)
            MaterialManager.attach_profile_switcher(host, lambda m: populate_profile_switch_menu(
                m, "sinincheon", lambda pid: chosen.append(pid), lambda: managed.append(True)
            ))
            self.assertEqual(host._profile_switch_btn.cget("fg"), sinincheon.theme_colors()["fg"])
        finally:
            root.destroy()

    def test_env_diagnostics_reports_packages_profiles_and_stale_locks(self):
        from pathlib import Path
        from site_apps.central.src.services import env_diagnostics as diag

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inv = root / "Material_Inventory.xlsx"
            inv.write_bytes(b"placeholder")
            prof_root = root / "profiles"
            sin_data = prof_root / "sinincheon" / "data"
            sin_data.mkdir(parents=True)
            (sin_data / "power_claims.lock").write_text("locked", encoding="utf-8")
            (prof_root / "sinincheon" / "profile.json").write_text(
                '{"display_name":"#1~4CC","site_type":"annual_contract","inventory_mode":"shared"}',
                encoding="utf-8",
            )
            with patch.object(site_profile, "get_profiles_root", return_value=str(prof_root)), \
                 patch.object(diag, "get_external_data_root", return_value=str(root)), \
                 patch.dict(os.environ, {"PMI_SININCHEON_REPORT_DATA_DIR": "", "PMI_SMB_SHARED_DATA_DIR": ""}, clear=False):
                report = diag.run_diagnostics(default_db_path=str(inv))
                text = diag.format_diagnostics_report(report)
            self.assertTrue(report["ok"])
            self.assertTrue(any("power_claims.lock" in w for w in report["warnings"]))
            self.assertIn("NDT-Pro PC 환경 · 경로 자가진단", text)
            self.assertIn("#1~4CC", text)


if __name__ == "__main__":
    unittest.main()

