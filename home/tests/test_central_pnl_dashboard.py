"""Tests for Central daily & monthly P&L dashboard and quota alerts."""

import json
import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.services.pnl_dashboard_service import (
    build_pnl_report,
    compute_quota_alerts,
    daily_regular_wage,
    extract_worker_rank,
)


class CentralPnLDashboardTest(unittest.TestCase):
    def setUp(self):
        self.billing_cfg = {
            "MATERIAL_COST": {
                "PAUT_300A 이상": 37559,
                "MT_MT": 411,
                'RT_3 1/3 x 12"': 2608,
            },
            "LABOR_COST": {
                "열배관": {
                    "일반": {
                        "PAUT_300A 이상": 65200,
                        "MT_MT": 29771,
                        'RT_3 1/3 x 12"': 24185,
                    },
                    "야간": {
                        "PAUT_300A 이상": 97800,
                        "MT_MT": 44659,
                        'RT_3 1/3 x 12"': 36277,
                    },
                }
            },
        }
        self.salaries = {
            "부장": 48000000,  # 200,000 KRW / day (48,000,000 / 240)
            "계장": 36000000,  # 150,000 KRW / day (36,000,000 / 240)
            "기사": 24000000,  # 100,000 KRW / day
        }

    def test_se75_six_unique_days_only_in_depreciation(self):
        from site_apps.central.src.services.pnl_dashboard_service import compute_daily_costs_from_inputs
        history = {f"2026-10-{d:02d}": {"equip_data": {"RT장비": {"금일": 1}}}
                   for d in range(1, 7)}
        costs = compute_daily_costs_from_inputs(pd.DataFrame(), history=history)
        self.assertEqual(len(costs), 6)
        self.assertEqual(sum(r["depreciation_cost"] for r in costs.values()), 343333)
        for row in costs.values():
            self.assertEqual(row["expense_cost"], row["site_consumables_cost"])
            self.assertEqual(row["equipment"], [("Se-75", 1, row["isotope_cost"])])

    def test_worker_rank_and_daily_wage(self):
        self.assertEqual(extract_worker_rank("부장 주진철", self.salaries), "부장")
        self.assertEqual(extract_worker_rank("(야간) 계장 박상태", self.salaries), "계장")
        self.assertEqual(daily_regular_wage("부장 주진철", self.salaries), 200000)
        self.assertEqual(daily_regular_wage("계장 박상태", self.salaries), 150000)

    def test_mixed_day_is_counted_once(self):
        day = "2026-12-01"
        history = {day: {"ndt_results": [
            {"검사방법": "MT", "MT": 1},
            {"검사방법": "PT", "PT": 2},
        ]}}
        report = build_pnl_report(
            history=history, daily_usage_df=pd.DataFrame([{"Date": day, "User": "부장 주진철"}]),
            materials_df=pd.DataFrame(), billing_config=self.billing_cfg,
            base_salaries=self.salaries, expected_quantities={},
        )
        [row] = report["daily_rows"]
        self.assertEqual(row["quantities"], {"MT": 1, "PT": 2})

    def test_unpriced_quantity_and_partial_mt_rate(self):
        day = "2026-11-06"
        mt = {"검사방법": "MT", "MT": 2}
        def report(details):
            return build_pnl_report(
                history={day: {"ndt_results": details}},
                daily_usage_df=pd.DataFrame([{"Date": day, "User": "부장 A"}]),
                materials_df=pd.DataFrame(), billing_config=self.billing_cfg,
                base_salaries=self.salaries, expected_quantities={},
            )["daily_rows"][0]

        normal = report([mt])
        mixed = report([mt, {"검사방법": "PAUT", "PAUT": 3}])
        self.assertEqual(mixed["revenue"], normal["revenue"])
        self.assertEqual(mixed["billed_quantities"], {"MT": 2, "PAUT": 0})
        self.assertEqual(mixed["quantities"]["PAUT"], 3)
        unresolved = report([{"검사방법": "PAUT", "PAUT": 3}])
        self.assertTrue(unresolved["is_confirmed"])
        self.assertEqual(unresolved["revenue"], 0)
        self.assertEqual(unresolved["profit"], -unresolved["total_cost"])
        self.assertGreater(unresolved["total_cost"], 0)
        self.assertEqual(unresolved["billed_quantities"], {"PAUT": 0})
        self.assertIn("PAUT 규격 미확인", unresolved["pricing_issues"])
        self.assertFalse(normal["pricing_issues"])
        del self.billing_cfg["LABOR_COST"]["열배관"]["일반"]["MT_MT"]
        partial = report([mt])
        self.assertEqual(partial["revenue"], 822)
        self.assertIn("MT 일반 노무비 단가 누락·0원", partial["pricing_issues"])
        self.assertTrue(partial["pricing_issues"])
        del self.billing_cfg["MATERIAL_COST"]["MT_MT"]
        zero = report([mt])
        self.assertEqual(zero["billed_quantities"]["MT"], 0)
    def test_deduplicates_workers_ot_and_applies_site_expenses_and_depreciation(self):
        history = {
            "2026-12-20": {
                "equip_data": {"PAUT장비": {"금일": "1"}, "PAUT스캐너": {"금일": "1"}},
                "ndt_results": [
                    {"검사방법": "PAUT", "관경": "400A", "근무구분": "주간", "PAUT": 10.0},
                ],
            },
            "2026-12-21": {
                "equip_data": {"MT장비": {"금일": "1"}},
                "ndt_results": [
                    {"검사방법": "MT", "관경": "100A", "근무구분": "주간", "MT": 1.0},
                ],
            },
        }
        daily_df = pd.DataFrame([
            {
                "Date": "2026-12-20",
                "Site": "중앙지사",
                "EntryTime": "2026-12-20 18:00:00",
                "User": "부장 주진철",
                "WorkTime": "09:00~20:00",
                "OT": "2시간 (8,000원)",
                "User2": "계장 박상태",
                "WorkTime2": "09:00~20:00",
                "OT2": "2시간 (8,000원)",
                "MaterialID": "M1",
                "Usage": 2,
                "출장비": 30000,
                "일식": 20000,
                "차량번호": "91주8839 (스타렉스)",
            },
            {
                "Date": "2026-12-20",
                "Site": "중앙지사",
                "EntryTime": "2026-12-20 18:00:00",
                "User": "부장 주진철",
                "WorkTime": "09:00~20:00",
                "OT": "2시간 (8,000원)",
                "User2": "계장 박상태",
                "WorkTime2": "09:00~20:00",
                "OT2": "2시간 (8,000원)",
                "MaterialID": "M2",
                "Usage": 1,
                "출장비": 30000,
                "일식": 20000,
                "차량번호": "91주8839 (스타렉스)",
            },
            # Standalone vehicle-inspection row must NOT be counted as a worker
            {
                "Date": "2026-12-20",
                "Site": "중앙지사",
                "EntryTime": "2026-12-20 19:00:00",
                "User": "차량점검",
                "MaterialID": "차량점검",
                "Usage": 0,
                "차량번호": "91주8839 (스타렉스)",
            },
            # Deficit day: 2 workers sent out, tiny 1m MT inspection
            {
                "Date": "2026-12-21",
                "Site": "중앙지사",
                "EntryTime": "2026-12-21 18:00:00",
                "User": "부장 주진철",
                "WorkTime": "09:00~18:00",
                "OT": "",
                "User2": "계장 박상태",
                "WorkTime2": "09:00~18:00",
                "OT2": "",
                "MaterialID": "",
                "Usage": 0,
                "출장비": 0,
                "일식": 0,
            },
        ])
        mat_df = pd.DataFrame([
            {"MaterialID": "M1", "원가": 5000},
            {"MaterialID": "M2", "원가": 10000},
        ])

        report = build_pnl_report(
            history=history,
            daily_usage_df=daily_df,
            materials_df=mat_df,
            billing_config=self.billing_cfg,
            base_salaries=self.salaries,
            target_ym="2026-12",
        )

        rows = {r["date"]: r for r in report["daily_rows"]}
        d20 = rows["2026-12-20"]
        self.assertEqual(rows["2026-12-21"]["quantities"], {"MT": 1})
        self.assertEqual(d20["worker_count"], 2)
        self.assertEqual(d20["vehicle_count"], 1)
        self.assertEqual(d20["regular_labor"], 350000)
        self.assertEqual(d20["ot_cost"], 16000)
        self.assertEqual(d20["material_cost"], 20000)
        self.assertEqual(d20["travel_meal_cost"], 50000)
        self.assertEqual(d20["vehicle_maint_cost"], 6667)
        self.assertEqual(d20["site_consumables_cost"], 5000)
        self.assertEqual(d20["insurance_cost"], round(366000 * 0.108644))
        self.assertEqual(
            d20["expense_cost"],
            50000 + 6667 + 5000 + round(366000 * 0.108644),
        )
        self.assertEqual(d20["depreciation_cost"], 66667)
        self.assertGreater(d20["revenue"], 1500000)
        self.assertGreater(d20["profit"], 1000000)

        d21 = rows["2026-12-21"]
        self.assertEqual(d21["depreciation_cost"], 222)
        self.assertLess(d21["profit"], 0)
        self.assertEqual(report["summary"]["deficit_days"], 1)

    def test_strict_supervisor_quantity_and_daily_usage_cost_separation(self):
        history = {
            "2026-10-20": {
                "equip_data": {"MT장비": {"금일": "1"}},
                "ndt_results": [
                    {"검사방법": "MT", "관경": "125A", "근무구분": "주간", "MT": 6.2},
                ],
            },
            "2026-10-23": {
                "equip_data": {"RT장비": {"금일": "1"}},
                "ndt_results": [
                    {
                        "검사방법": "RT",
                        "관경": "150A",
                        "규격": '3 1/3 X 12"',
                        "근무구분": "주간",
                        "RT_OR": "45",
                        "RT_RE": "0",
                    }
                ],
            },
        }
        daily_df = pd.DataFrame([
            # MT day: chemicals & Starex come from 일일일보, quantity/revenue from 감독일보
            {
                "Date": "2026-10-20",
                "Site": "중앙지사",
                "EntryTime": "2026-10-20 17:30:00",
                "검사방법": "MT",
                "장비명": "MY-2 YOKE AC",
                "User": "부장 주진철",
                "WorkTime": "09:00~18:00",
                "Usage": 99.0,  # Ignored for revenue! Supervisor log 6.2m is used
                "NDT_백색페인트": 1,
                "NDT_흑색자분": 1,
                "차량번호": "90서8616",
                "검사비": 9999999,  # Ignored!
            },
            # RT day: DailyUsage says 60 films, but 감독일보 says 45 films -> 45 films must win!
            {
                "Date": "2026-10-23",
                "Site": "중앙지사",
                "EntryTime": "2026-10-23 22:00:00",
                "검사방법": "RT",
                "장비명": "Se-75",
                "MaterialID": "406.0",
                "Usage": 60,
                "FilmCount": 60,
                "User": "부장 주진철",
                "WorkTime": "09:00~18:00",
                "차량번호": "81두1580 (탑차)",
            },
            # Unlogged day (present ONLY in 일일일보, NOT in 감독일보)
            {
                "Date": "2026-10-25",
                "Site": "중앙지사",
                "EntryTime": "2026-10-25 18:00:00",
                "검사방법": "PAUT",
                "장비명": "PAUT MX2",
                "User": "부장 주진철",
                "WorkTime": "09:00~18:00",
                "Usage": 10.0,
                "검사비": 2500000,
                "차량번호": "90서8616",
            },
        ])
        budget_df = pd.DataFrame([
            {
                "Site": "중앙지사",
                "MaterialDetail": json.dumps([
                    {"qty": "10", "price": "2,200"},
                    {"qty": "1", "price": "2,950"},
                    {"qty": "10", "price": "2,700"},
                    {"qty": "10", "price": "3,000"},
                    {"qty": "10", "price": "2,600"},
                    {"qty": "490", "price": "1,700"},
                    {"qty": "2", "price": "100,000"},
                    {"qty": "6", "price": "23,000"},
                    {"qty": "6", "price": "23,000"},
                    {"qty": "6", "price": "3,500"},
                    {"qty": "1", "price": "10300000"},
                ]),
                "ExpenseDetail": "{}",
            }
        ])

        # Default strict mode: unlogged day (2026-10-25) is excluded
        strict_report = build_pnl_report(
            history=history,
            daily_usage_df=daily_df,
            materials_df=pd.DataFrame([{"MaterialID": "406.0", "품목명": "Se-75", "원가": 0}]),
            billing_config=self.billing_cfg,
            base_salaries=self.salaries,
            budget_df=budget_df,
            vehicles=["90서8616 (스타렉스)", "81두1580 (탑차)"],
            include_indirect=False,
            include_unlogged_days=False,
            target_ym="2026-10",
        )
        self.assertEqual(strict_report["unlogged_days"], ["2026-10-25"])
        self.assertEqual(strict_report["summary"]["unlogged_day_count"], 1)
        rows = {r["date"]: r for r in strict_report["daily_rows"]}
        self.assertNotIn("2026-10-25", rows)

        mt_day = rows["2026-10-20"]
        self.assertEqual(mt_day["quantities"]["MT"], 6.2)
        self.assertEqual(mt_day["material_cost"], 5600)
        self.assertEqual(sum(item[-1] for item in mt_day["material_details"]), 5600)
        self.assertEqual(mt_day["vehicle_maint_cost"], 6667)
        self.assertLess(mt_day["revenue"], 1000000)  # Uses 감독일보 6.2m, NOT 일일일보 9,999,999

        rt_day = rows["2026-10-23"]
        self.assertEqual(rt_day["rt_film_count"], 45)         # Strictly 감독일보 45 films (NOT 60)
        self.assertEqual(rt_day["material_cost"], 85095)      # 45 * 1,891
        self.assertEqual([item[-1] for item in rt_day["material_details"]], [76500, 4140, 4140, 315])
        self.assertEqual(rt_day["isotope_cost"], 57222)
        self.assertEqual(rt_day["depreciation_cost"], 16667 + 57222)

        # Optional unlogged view: shows 2026-10-25 with 0 revenue & '감독미작성'
        unlogged_report = build_pnl_report(
            history=history,
            daily_usage_df=daily_df,
            materials_df=pd.DataFrame([{"MaterialID": "406.0", "품목명": "Se-75", "원가": 0}]),
            billing_config=self.billing_cfg,
            base_salaries=self.salaries,
            budget_df=budget_df,
            vehicles=["90서8616 (스타렉스)", "81두1580 (탑차)"],
            include_indirect=True,
            include_unlogged_days=True,
            target_ym="2026-10",
        )
        u_rows = {r["date"]: r for r in unlogged_report["daily_rows"]}
        self.assertIn("2026-10-25", u_rows)
        self.assertEqual(u_rows["2026-10-25"]["revenue"], 0)
        self.assertIsNone(u_rows["2026-10-25"]["margin_pct"])
        self.assertTrue(u_rows["2026-10-25"]["provisional"])
        summary = unlogged_report["summary"]
        self.assertEqual(summary["settled_profit"] + summary["provisional_profit"], summary["profit"])
        self.assertEqual(summary["provisional_profit"], sum(
            row["profit"] for row in u_rows.values() if row.get("pricing_issues") or not row["is_confirmed"]
        ))
        for row in u_rows.values():
            self.assertEqual(sum(row["wages"].values()), row["regular_labor"])
            self.assertEqual(round(sum(q * rate for _, q, rate in row["equipment"])), row["depreciation_cost"])
        self.assertEqual(unlogged_report["summary"]["unlogged_cost"], u_rows["2026-10-25"]["total_cost"])
        self.assertEqual(strict_report["summary"]["unlogged_cost"], u_rows["2026-10-25"]["direct_cost"])
        self.assertEqual(u_rows["2026-10-25"]["source"], "감독미작성")
        # Unlogged days must be tracked separately rather than inflating confirmed deficit_days
        self.assertEqual(unlogged_report["summary"]["confirmed_work_days"], 2)
        self.assertEqual(unlogged_report["summary"]["displayed_unlogged_days"], 1)
        self.assertEqual(unlogged_report["summary"]["deficit_days"], 0)
        self.assertEqual(
            u_rows["2026-10-23"]["indirect_cost"],
            round(rt_day["direct_cost"] * 0.17),
        )

    def test_monthly_overrun_is_already_in_revenue(self):
        history = {
            f"2026-{month}-01": {"ndt_results": [
                {"검사방법": "MT", "MT": qty, "근무구분": "야간"}
            ]} for month, qty in (("08", 8), ("09", 5), ("10", 2))
        }
        def report(month):
            return build_pnl_report(
                history=history, daily_usage_df=pd.DataFrame(), materials_df=pd.DataFrame(),
                billing_config=self.billing_cfg, base_salaries=self.salaries,
                expected_quantities={"MT_전체(야간)": "10"}, target_ym=month,
            )
        sep = report("2026-09")
        row = next(a for a in sep["quota_alerts"] if a["key"] == "MT_전체(야간)")
        self.assertEqual(row["period_excess"], 3)
        self.assertEqual(row["breakdown"][0][:4], ("2026-09-01", 8, 5, 3))
        self.assertEqual(sum(detail[-1] for detail in row["breakdown"]), row["overrun_revenue"])
        rate = sep["daily_rows"][0]["revenue"] // 5
        self.assertGreater(rate, 0)
        self.assertEqual(sep["summary"]["overrun_revenue"], 3 * rate)
        self.assertEqual(sep["summary"]["revenue"], 5 * rate)
        self.assertEqual(report("2026-10")["summary"]["overrun_revenue"], 2 * rate)
        self.assertEqual(report("전체")["summary"]["overrun_revenue"], 5 * rate)

    def test_quota_alerts_detect_warning_and_overrun(self):
        history = {
            "2026-12-01": {
                "ndt_results": [
                    {"검사방법": "PAUT", "관경": "250A", "근무구분": "주간", "PAUT": 4.5},
                    {"검사방법": "MT", "관경": "100A", "근무구분": "주간", "MT": 22.0},
                ]
            }
        }
        alerts = {a["key"]: a for a in compute_quota_alerts(history=history)}
        self.assertEqual(alerts["PAUT_250A"]["level"], "overrun")
        self.assertEqual(alerts["MT_전체(주간)"]["level"], "warning")
        self.assertEqual(alerts["PT_전체(주간)"]["level"], "normal")


if __name__ == "__main__":
    unittest.main()
