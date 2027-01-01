# -*- coding: utf-8 -*-
"""중소업체(smb_general) 실행예산·노무비 배분·원가 확정·엑셀 출력(8~13차) 검증."""
from datetime import date
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import openpyxl
import pandas as pd

from site_apps.central.src import site_profile
from site_apps.central.src.services import client_contract_store, smb_budget, smb_dashboard, smb_profit


def _create_smb_profile(root: Path):
    return site_profile.create_site_profile(
        profile_id="smb_budget_test",
        display_name="중소업체 원가테스트",
        site_type="smb_general",
        inventory_mode="shared",
    )


class SmbBudgetServiceTests(unittest.TestCase):
    def test_collect_and_filter_period_company_with_supply(self):
        with tempfile.TemporaryDirectory() as tmp, patch.object(
            site_profile, "get_profiles_root", return_value=tmp
        ):
            profile = _create_smb_profile(Path(tmp))
            client_contract_store.save_client_contract_store(
                {
                    "clients": [
                        {"client_id": "c1", "name": "한빛기공"},
                        {"client_id": "c2", "name": "대한배관"},
                        {"client_id": "c3", "name": "미실적거래처"},
                    ],
                    "contracts": [],
                },
                profile=profile,
            )
            daily = pd.DataFrame([
                {"Date": "2026-12-03", "업체명": "한빛기공", "검사방법": "RT", "검사량": 10, "단가": 15000, "출장비": 50000, "일식": 0, "검사비": 0},
                {"Date": "2026-12-04", "업체명": "한빛기공", "검사방법": "PT", "검사량": 1, "단가": 0, "출장비": 0, "일식": 0, "검사비": 320000},
                {"Date": "2026-12-04", "업체명": "대한배관", "검사방법": "MT", "검사량": 5, "단가": 20000, "출장비": 0, "일식": 0, "검사비": 0},
                {"Date": "2026-11-28", "업체명": "한빛기공", "검사방법": "UT", "검사량": 2, "단가": 30000, "출장비": 0, "일식": 0, "검사비": 0},
                {"Date": "미상날짜", "업체명": "한빛기공", "검사방법": "PT", "검사량": 1, "단가": 50000, "출장비": 0, "일식": 0, "검사비": 0},
            ])
            budget_df = pd.DataFrame([{"Site": "태양중공업"}])

            # 기본 드롭다운에는 일일기록·예산에 실제 있는 시공사만 노출 (미실적 마스터 거래처 제외)
            companies = smb_budget.collect_smb_companies(profile, daily, budget_df)
            self.assertEqual(companies, ["대한배관", "태양중공업", "한빛기공"])
            self.assertNotIn("미실적거래처", companies)

            # 전체 거래처 옵션 사용 시 마스터 거래처까지 포함
            all_companies = smb_budget.collect_smb_companies(profile, daily, budget_df, include_all_clients=True)
            self.assertIn("미실적거래처", all_companies)

            first_d, last_d = smb_budget.month_bounds("2026-12")
            period_all, filtered, undated = smb_budget.filter_period_company(daily, first_d, last_d, "한빛기공")
            self.assertEqual(len(period_all), 3)
            self.assertEqual(len(filtered), 2)
            self.assertEqual(undated, 1)
            # 10*15000 + 50000 = 200000, + 320000 = 520000
            self.assertEqual(smb_budget.aggregate_actual_revenue(filtered), 520000)

            latest_co, latest_month = smb_budget.latest_record_info(daily)
            self.assertEqual(latest_month, "2026-12")
            self.assertIn(latest_co, ("한빛기공", "대한배관"))

            months = smb_budget.collect_smb_months(profile, daily)
            self.assertIn("2026-12", months)
            self.assertIn("2026-11", months)
            self.assertEqual(months, sorted(months, reverse=True))

            # 시공사/Company 혼합 컬럼에서도 누락 없이 추출되는지 검증
            mixed = pd.DataFrame([
                {"Date": "2026-12-21", "업체명": "", "시공사": "현대건설"},
                {"Date": "2026-12-17", "업체명": "함감속기제작소", "시공사": ""},
                {"Date": "2026-12-01", "업체명": "", "Company": "나라삼양감속기"},
            ])
            self.assertEqual(
                smb_budget.collect_smb_companies(None, mixed, None),
                ["나라삼양감속기", "함감속기제작소", "현대건설"],
            )
            self.assertEqual(smb_budget.latest_record_info(mixed), ("현대건설", "2026-12"))

    def test_labor_allocation_modes_and_validation(self):
        # 같은 날 같은 작업자(주진철 부장)가 한빛기공 2시간 + 대한배관 6시간 근무 (한빛기공은 동일 시간대 품목 2줄)
        daily = pd.DataFrame([
            {"Date": "2026-12-05", "업체명": "한빛기공", "User": "[부장] 주진철", "WorkTime": "09:00~11:00"},
            {"Date": "2026-12-05", "업체명": "한빛기공", "User": "[부장] 주진철", "WorkTime": "09:00~11:00"},
            {"Date": "2026-12-05", "업체명": "대한배관", "User": "주진철", "WorkTime": "12:00~18:00"},
            {"Date": "2026-12-06", "업체명": "한빛기공", "User": "[대리] 우명광", "WorkTime": "4h"},
        ])
        first_d, last_d = smb_budget.month_bounds("2026-12")
        period_all, hanbit, _ = smb_budget.filter_period_company(daily, first_d, last_d, "한빛기공")

        # 1) 일 단위: 한빛기공 주진철 1일, 우명광 1일
        by_day = smb_budget.weighted_rank_days(period_all, hanbit, "일 단위", "한빛기공")
        self.assertAlmostEqual(by_day["부장"]["주진철"], 1.0)
        self.assertAlmostEqual(by_day["대리"]["우명광"], 1.0)

        # 2) 시간 기준(8h=1일): 한빛기공 주진철 2/8=0.25일, 우명광 4/8=0.5일
        by_hour = smb_budget.weighted_rank_days(period_all, hanbit, "시간 기준", "한빛기공")
        self.assertAlmostEqual(by_hour["부장"]["주진철"], 0.25)
        self.assertAlmostEqual(by_hour["대리"]["우명광"], 0.5)

        # 3) 업체별 시간 비율: 12/05 주진철 2/(2+6)=0.25, 12/06 우명광 4/4=1.0
        by_ratio = smb_budget.weighted_rank_days(period_all, hanbit, "업체별 시간 비율", "한빛기공")
        self.assertAlmostEqual(by_ratio["부장"]["주진철"], 0.25)
        self.assertAlmostEqual(by_ratio["대리"]["우명광"], 1.0)

        # 4) 근무시간 누락 시 시간 기반 모드 오류 발생
        bad = pd.DataFrame([
            {"Date": "2026-12-07", "업체명": "한빛기공", "User": "주진철", "WorkTime": ""},
        ])
        with self.assertRaises(ValueError):
            smb_budget.weighted_rank_days(bad, bad, "시간 기준", "한빛기공")

    def test_unified_cost_calculation_vehicle_extract_and_split(self):
        calc = smb_budget.calculate(
            revenue=2_000_000,
            labor=600_000,
            material=150_000,
            expense=250_000,
            outsource=200_000,
        )
        # direct = 1,200,000; indirect = round((1,200,000 - 200,000) * 0.17) = 170,000
        self.assertEqual(calc["direct"], 1_200_000)
        self.assertEqual(calc["indirect"], 170_000)
        self.assertEqual(calc["cost"], 1_370_000)
        self.assertEqual(calc["profit"], 630_000)
        self.assertAlmostEqual(calc["margin"], 31.5)

        exp_detail = {
            "site_expense": [
                {"cat": "차량유지비", "cont": "유류대", "ppl": "N/A", "qty": "3", "price": "6667"},
                {"cat": "복리후생비", "cont": "식대", "ppl": "2", "qty": "3", "price": "10000"},
            ],
            "depreciation": [
                {"item": "스타렉스(12가3456)", "qty": "1", "days": "3", "rate": "10000"},
                {"item": "PAUT 장비", "qty": "1", "days": "3", "rate": "50000"},
            ],
            # 실제 ExpenseProfitDetailWidget.get_data()가 반환하는 list 형태 검증
            "_depreciation_precise_rates": [10000.0, 50000.0],
        }
        vehicle = smb_budget.extract_vehicle_expense(exp_detail, max_expense=calc["expense"])
        self.assertEqual(vehicle, round(3 * 6667 + 3 * 10000))

        split = smb_budget.cost_split(calc, vehicle)
        self.assertEqual(split["인건비"], calc["labor"])
        self.assertEqual(split["자재비"], calc["material"])
        self.assertEqual(split["차량비"], vehicle)
        self.assertEqual(sum(split.values()), calc["cost"])

    def test_confirm_monthly_cost_syncs_profit_and_dashboard(self):
        with tempfile.TemporaryDirectory() as tmp, patch.object(
            site_profile, "get_profiles_root", return_value=tmp
        ):
            profile = _create_smb_profile(Path(tmp))
            client_contract_store.save_client_contract_store(
                {
                    "clients": [{"client_id": "c1", "name": "한빛기공"}],
                    "contracts": [],
                },
                profile=profile,
            )
            daily = pd.DataFrame([
                {"Date": "2026-12-10", "업체명": "한빛기공", "검사방법": "RT", "검사량": 20, "단가": 100000, "출장비": 0, "일식": 0, "검사비": 0},
            ])
            actual = smb_budget.calculate(2_000_000, 600_000, 150_000, 250_000, 100_000)
            vehicle = 50_000

            # 확정 전에는 None
            self.assertIsNone(smb_budget.get_confirmed_cost(profile, "2026-12", "한빛기공"))

            res = smb_budget.confirm_monthly_cost(
                profile, "2026-12", "한빛기공", actual, vehicle, memo="실행예산 확정 (업체별 시간 비율)"
            )
            self.assertEqual(res["total_cost"], actual["cost"])

            # 확정 후 get_confirmed_cost 조회 일치 확인
            confirmed = smb_budget.get_confirmed_cost(profile, "2026-12", "한빛기공")
            self.assertIsNotNone(confirmed)
            self.assertEqual(confirmed["total"], actual["cost"])

            # 손익 분석과 정확히 1원 단위 일치 확인
            store = client_contract_store.load_client_contract_store(profile, strict=True)
            details, undated = smb_profit.analyze(daily, store, "2026", "12", "한빛기공")
            self.assertEqual(undated, 0)
            self.assertEqual(len(details), 1)
            summary = smb_profit.summarize(details)[0]
            self.assertEqual(summary["sales"], 2_000_000)
            self.assertEqual(summary["expense"], actual["cost"])
            self.assertEqual(summary["cost"]["인건비"], actual["labor"])
            self.assertEqual(summary["cost"]["자재비"], actual["material"])
            self.assertEqual(summary["cost"]["차량비"], vehicle)
            self.assertEqual(summary["profit"], actual["profit"])
            self.assertEqual(summary["missing"], 0)

            # 통합 업무 대시보드 KPI와도 정확히 일치 확인
            dash_res = smb_dashboard.dashboard(daily, profile, "2026", "12", "한빛기공")
            self.assertIsNotNone(dash_res["total"])
            self.assertEqual(dash_res["total"]["sales"], 2_000_000)
            self.assertEqual(dash_res["total"]["expense"], actual["cost"])
            self.assertEqual(dash_res["total"]["profit"], actual["profit"])
            self.assertEqual(dash_res["total"]["missing"], 0)

            # '전체' 시공사는 확정 거부
            with self.assertRaises(ValueError):
                smb_budget.confirm_monthly_cost(profile, "2026-12", "전체", actual, vehicle)

    def test_estimate_monthly_cost_and_dashboard_auto_profit_view(self):
        with tempfile.TemporaryDirectory() as tmp, patch.object(
            site_profile, "get_profiles_root", return_value=tmp
        ):
            profile = _create_smb_profile(Path(tmp))
            # 실제 현대건설 2026-12-21 PMI 1일 작업 케이스 재현
            daily = pd.DataFrame([
                {
                    "Date": "2026-12-21",
                    "업체명": "현대건설",
                    "검사방법": "PMI",
                    "검사량": 15,
                    "단가": 12000,
                    "출장비": 300000,
                    "일식": 0,
                    "검사비": 480000,
                    "User": "부장 주진철",
                    "WorkTime": "(주간) 09:00~20:00",
                    "OT": "2h (8,000원)",
                    "차량번호": "12가3456(스타렉스)",
                    "장비명": "XL2 100G",
                },
                {
                    "Date": "2026-12-01",
                    "업체명": "나라삼양감속기",
                    "검사방법": "MT",
                    "검사량": 30,
                    "단가": 11600,
                    "출장비": 0,
                    "일식": 0,
                    "검사비": 348000,
                    "User": "부장 주진철",
                    "WorkTime": "(주간) 09:00~18:00",
                    "장비명": "MY-2 YOKE AC",
                },
            ])
            est = smb_budget.estimate_monthly_cost(daily, "2026-12", "현대건설")
            # 공사실행예산서와 1원 단위 일치 검증
            self.assertEqual(est["actual"]["revenue"], 480_000)
            self.assertEqual(est["actual"]["labor"], 249_719)
            self.assertEqual(est["actual"]["expense"], 55_464)
            self.assertEqual(est["actual"]["indirect"], 51_881)
            self.assertEqual(est["actual"]["cost"], 357_064)
            self.assertEqual(est["actual"]["profit"], 122_936)
            self.assertAlmostEqual(est["actual"]["margin"], 25.6116, places=2)

            # 대시보드 자동산출 포함 모드: 미확정이어도 총원가·손익·이익률 기본 표시
            view_auto = smb_budget.build_dashboard_profit_view(daily, profile, include_estimated=True)
            self.assertEqual(view_auto["total"]["sales"], 828_000)
            self.assertIsNotNone(view_auto["total"]["expense"])
            self.assertIsNotNone(view_auto["total"]["profit"])
            self.assertIsNotNone(view_auto["total"]["margin"])
            self.assertEqual(view_auto["total"]["unconfirmed"], 2)
            self.assertEqual(len(view_auto["unconfirmed_items"]), 2)

            # 자동산출 해제 시 기존 엄격 모드(손익 보류)
            view_strict = smb_budget.build_dashboard_profit_view(daily, profile, include_estimated=False)
            self.assertIsNone(view_strict["total"]["profit"])
            self.assertEqual(view_strict["total"]["missing"], 2)

    def test_export_summary_creates_two_sheets_and_prevents_overwrite(self):
        planned = smb_budget.calculate(2_500_000, 700_000, 200_000, 200_000, 0)
        actual = smb_budget.calculate(2_000_000, 600_000, 150_000, 250_000, 100_000)
        details = {
            "labor_planned": {"부장": {"personnel": "1", "period": "3", "unit_price": "233333"}},
            "labor_actual": {"부장": {"personnel": "1", "period": "2.5", "unit_price": "240000"}},
            "material_planned": [{"name": "RT 필름", "spec": "D7", "qty": "20", "price": "10000"}],
            "material_actual": [{"name": "RT 필름", "spec": "D7", "qty": "15", "price": "10000"}],
            "expense_planned": {"site_expense": [{"cat": "차량유지비", "item": "유류", "qty": "2", "price": "6667"}]},
            "expense_actual": {"site_expense": [{"cat": "차량유지비", "item": "유류", "qty": "3", "price": "6667"}]},
        }
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "smb_budget_report.xlsx"
            smb_budget.export_summary(
                out,
                ("한빛기공", "2026-12-01", "2026-12-31", "업체별 시간 비율"),
                planned,
                actual,
                50_000,
                details=details,
            )
            self.assertTrue(out.exists())
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ["실행예산 비교", "세부 원가 내역"])
            ws1 = wb["실행예산 비교"]
            values_col_a = [ws1.cell(r, 1).value for r in range(1, ws1.max_row + 1)]
            self.assertIn("직접원가", values_col_a)
            self.assertIn("간접비 (외주 제외 17%)", values_col_a)
            self.assertIn("총원가", values_col_a)
            self.assertIn("손익 연동 원가 배분 (확정 기준)", values_col_a)
            # 총원가 행 검증
            cost_row = values_col_a.index("총원가") + 1
            self.assertEqual(ws1.cell(cost_row, 2).value, planned["cost"])
            self.assertEqual(ws1.cell(cost_row, 3).value, actual["cost"])

            ws2 = wb["세부 원가 내역"]
            self.assertGreaterEqual(ws2.max_row, 5)
            wb.close()

            # 덮어쓰기 거부 확인
            with self.assertRaises(FileExistsError):
                smb_budget.export_summary(
                    out,
                    ("한빛기공", "2026-12-01", "2026-12-31", "업체별 시간 비율"),
                    planned,
                    actual,
                    50_000,
                    details=details,
                )


class SmbBudgetUiSmokeTests(unittest.TestCase):
    def test_budget_kpi_mode_switch_and_unified_totals(self):
        import tkinter as tk
        from types import SimpleNamespace
        from site_apps.central.src.views import budget_view

        try:
            root = tk.Tk()
            root.withdraw()
        except tk.TclError:
            self.skipTest("Tk display not available")

        try:
            dummy = SimpleNamespace(
                root=root,
                site_profile=SimpleNamespace(site_type="smb_general", profile_id="smb_test"),
                budget_kpi_mode=tk.StringVar(value="planned"),
                ent_budget_revenue=tk.Entry(root),
                ent_budget_unit_price=tk.Entry(root),
                ent_budget_labor=tk.Entry(root),
                ent_budget_material=tk.Entry(root),
                ent_budget_expense=tk.Entry(root),
                ent_budget_outsource=tk.Entry(root),
                ent_budget_profit=tk.Entry(root),
                ent_budget_margin=tk.Entry(root),
                ent_budget_actual_revenue=tk.Entry(root),
                ent_budget_actual_unit_price=tk.Entry(root),
                ent_budget_actual_labor=tk.Entry(root),
                ent_budget_actual_material=tk.Entry(root),
                ent_budget_actual_expense=tk.Entry(root),
                ent_budget_actual_outsource=tk.Entry(root),
                ent_budget_actual_profit=tk.Entry(root),
                ent_budget_actual_margin=tk.Entry(root),
                ent_budget_diff_revenue=tk.Entry(root),
                ent_budget_diff_unit_price=tk.Entry(root),
                ent_budget_diff_labor=tk.Entry(root),
                ent_budget_diff_material=tk.Entry(root),
                ent_budget_diff_expense=tk.Entry(root),
                ent_budget_diff_outsource=tk.Entry(root),
                ent_budget_diff_profit=tk.Entry(root),
                ent_budget_diff_margin=tk.Entry(root),
                lbl_kpi_rev_title=tk.Label(root),
                lbl_kpi_direct_title=tk.Label(root),
                lbl_kpi_indirect_title=tk.Label(root),
                lbl_kpi_cost_title=tk.Label(root),
                lbl_kpi_profit_title=tk.Label(root),
                lbl_kpi_margin_title=tk.Label(root),
                lbl_kpi_rev=tk.Label(root),
                lbl_kpi_direct=tk.Label(root),
                lbl_kpi_indirect=tk.Label(root),
                lbl_kpi_cost=tk.Label(root),
                lbl_kpi_profit=tk.Label(root),
                lbl_kpi_margin=tk.Label(root),
                lbl_budget_summary_headline=tk.Label(root),
                lbl_budget_summary_costs=tk.Label(root),
            )
            dummy.ent_budget_revenue.insert(0, "2,000,000")
            dummy.ent_budget_labor.insert(0, "500,000")
            dummy.ent_budget_material.insert(0, "100,000")
            dummy.ent_budget_expense.insert(0, "100,000")
            dummy.ent_budget_outsource.insert(0, "100,000")

            dummy.ent_budget_actual_revenue.insert(0, "1,800,000")
            dummy.ent_budget_actual_labor.insert(0, "400,000")
            dummy.ent_budget_actual_material.insert(0, "100,000")
            dummy.ent_budget_actual_expense.insert(0, "100,000")
            dummy.ent_budget_actual_outsource.insert(0, "0")

            # 사전원가 모드 확인: direct=800,000, indirect=(800,000-100,000)*0.17=119,000, cost=919,000
            budget_view._update_budget_kpis_impl(dummy)
            self.assertEqual(dummy.lbl_kpi_rev_title.cget("text"), "계약금액(사전)")
            self.assertEqual(dummy.lbl_kpi_direct.cget("text"), "800,000원")
            self.assertEqual(dummy.lbl_kpi_indirect.cget("text"), "119,000원")
            self.assertEqual(dummy.lbl_kpi_cost.cget("text"), "919,000원")
            self.assertEqual(dummy.lbl_kpi_profit.cget("text"), "1,081,000원")

            # 사후원가 모드로 전환: direct=600,000, indirect=102,000, cost=702,000, profit=1,098,000
            dummy.budget_kpi_mode.set("actual")
            budget_view._update_budget_kpis_impl(dummy)
            self.assertEqual(dummy.lbl_kpi_rev_title.cget("text"), "공급가액(사후)")
            self.assertEqual(dummy.lbl_kpi_direct.cget("text"), "600,000원")
            self.assertEqual(dummy.lbl_kpi_indirect.cget("text"), "102,000원")
            self.assertEqual(dummy.lbl_kpi_cost.cget("text"), "702,000원")
            self.assertEqual(dummy.lbl_kpi_profit.cget("text"), "1,098,000원")
        finally:
            root.destroy()

    def test_load_budget_to_form_keeps_selected_smb_company_when_no_saved_budget(self):
        import tkinter as tk
        from tkinter import ttk
        from types import SimpleNamespace
        from site_apps.central.src.app import MaterialManager

        try:
            root = tk.Tk()
            root.withdraw()
        except tk.TclError:
            self.skipTest("Tk display not available")

        try:
            cb = ttk.Combobox(root, values=["나라삼양감속기", "함감속기제작소", "현대건설"])
            cb.set("현대건설")
            cleared = []
            dummy = SimpleNamespace(
                root=root,
                site_profile=SimpleNamespace(site_type="smb_general"),
                cb_budget_site=cb,
                budget_df=pd.DataFrame(),
                _budget_loaded_site="",
                _budget_baseline={"fields": {}},
                _capture_budget_input=lambda: {"fields": {}},
                clear_budget_form=lambda: cleared.append(True),
            )
            MaterialManager._load_budget_to_form(dummy, "현대건설", silent=True)
            self.assertEqual(cb.get(), "현대건설")
            self.assertEqual(dummy._budget_loaded_site, "현대건설")

            # 다른 신규 시공사로 전환해도 유지되어야 함
            cb.set("나라삼양감속기")
            MaterialManager._load_budget_to_form(dummy, "나라삼양감속기", silent=True)
            self.assertEqual(cb.get(), "나라삼양감속기")
            self.assertEqual(dummy._budget_loaded_site, "나라삼양감속기")
            self.assertEqual(len(cleared), 1)
        finally:
            root.destroy()

    def test_smb_expense_and_labor_widgets_start_at_zero_without_central_annual_defaults(self):
        import tkinter as tk
        from site_apps.central.src.views.components import ExpenseProfitDetailWidget, LaborCostDetailWidget

        try:
            root = tk.Tk()
            root.withdraw()
        except tk.TclError:
            self.skipTest("Tk display not available")

        try:
            for mode in ("planned", "actual"):
                exp_w = ExpenseProfitDetailWidget(
                    root,
                    budget_mode=mode,
                    prefill_outsource=False,
                    prefill_quantities=False,
                )
                exp_w.calculate_all()
                self.assertEqual(exp_w.get_total_cost(), 0.0)
                self.assertEqual(exp_w.grand_total, 0)
                # 실제 위젯 get_data() 반환값(list 형태 _depreciation_precise_rates)이 오류 없이 추출되는지 검증
                self.assertEqual(smb_budget.extract_vehicle_expense(exp_w.get_data()), 0)
                exp_w.reset()
                self.assertEqual(exp_w.get_total_cost(), 0.0)

            lab_w = LaborCostDetailWidget(root)
            lab_w.reset()
            # reset 후에도 기본 직급 일당 단가가 유지되어야 실적 반영 시 노무비가 0원이 되지 않음
            self.assertTrue(lab_w.entries["부장"]["unit_price"].get().strip())
            self.assertEqual(lab_w.entries["부장"]["personnel"].get().strip(), "")
            self.assertEqual(lab_w.get_total_cost(), 0.0)
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()

