"""Tests for Central contract estimate (산출내역서) Excel export/import."""

import json
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.services.contract_estimate_importer import (
    apply_billing_config_update,
    export_contract_estimate_template,
    parse_contract_estimate_excel,
)


class CentralContractEstimateImportTest(unittest.TestCase):
    def test_template_export_and_import_round_trip(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "estimate_template.xlsx"
            billing_cfg = {
                "MATERIAL_COST": {"PAUT_300A 이상": 37559, "MT_MT": 411},
                "LABOR_COST": {
                    "열배관": {
                        "일반": {"PAUT_300A 이상": 65200, "MT_MT": 29771},
                        "야간": {"PAUT_300A 이상": 97800, "MT_MT": 44659},
                    }
                },
            }
            export_contract_estimate_template(
                xlsx,
                expected_quantities={"PAUT_300A이상": "150", "MT_전체(주간)": "40"},
                billing_config=billing_cfg,
            )

            # Edit one row in the exported workbook to simulate user update
            wb = openpyxl.load_workbook(xlsx)
            ws = wb.active
            ws.cell(row=2, column=5, value=210)     # PAUT 300A이상 예상량
            ws.cell(row=2, column=6, value=39000)   # 재료비 단가
            ws.cell(row=2, column=7, value=70000)   # 노무비 단가(주간)
            ws.cell(row=3, column=7, value=105000)  # 노무비 단가(야간)
            wb.save(xlsx)
            wb.close()

            parsed = parse_contract_estimate_excel(xlsx)
            self.assertEqual(parsed["expected_quantities"]["PAUT_300A이상"], "210")
            self.assertEqual(parsed["expected_quantities"]["MT_전체(주간)"], "40")
            self.assertEqual(parsed["material_cost"]["PAUT_300A 이상"], 39000)
            self.assertEqual(parsed["labor_cost_day"]["PAUT_300A 이상"], 70000)
            self.assertEqual(parsed["labor_cost_night"]["PAUT_300A 이상"], 105000)
            self.assertEqual(len(parsed["matched_rows"]), 18)

    def test_parses_kdhc_style_sheet_and_skips_subtotals(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "kdhc_estimate.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "내역서"
            ws.append(["2027년 단가계약 산출내역서"])
            ws.append(["품명", "규격", "단위", "수량", "재료비 단가", "노무비 단가"])
            ws.append(["위상배열초음파(PAUT)", "300A이상 야간", "m", 700, 38000, 99000])
            ws.append(["방사선투과검사(RT)", '3 1/3 x 12" 주간', "매", 320, 9500, 53000])
            ws.append(["자분탐상검사(MT)", "주간", "m", 50, 450, 31000])
            ws.append(["침투탐상검사(PT)", "야간", "m", 5, 1200, 47000])
            ws.append(["소계", "", "", 1075, "", ""])
            ws.append(["합계", "", "", 1075, "", ""])
            wb.save(xlsx)
            wb.close()

            parsed = parse_contract_estimate_excel(xlsx)
            self.assertEqual(parsed["expected_quantities"]["PAUT_300A이상-야간"], "700")
            self.assertEqual(parsed["expected_quantities"]["RT_150A~100A"], "320")
            self.assertEqual(parsed["expected_quantities"]["MT_전체(주간)"], "50")
            self.assertEqual(parsed["expected_quantities"]["PT_전체(야간)"], "5")
            self.assertEqual(parsed["material_cost"]['RT_3 1/3 x 12"'], 9500)
            self.assertEqual(parsed["labor_cost_night"]["PAUT_300A 이상"], 99000)
            self.assertEqual(parsed["labor_cost_day"]["MT_MT"], 31000)
            self.assertEqual(parsed["labor_cost_night"]["PT_PT"], 47000)
            self.assertEqual(len(parsed["matched_rows"]), 4)

    def test_apply_billing_config_update_preserves_other_keys(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.json"
            cfg.write_text(
                json.dumps(
                    {
                        "CUSTOM_SETTING": "keep-me",
                        "MATERIAL_COST": {"PAUT_300A 이상": 37559, "PT_PT": 1177},
                        "LABOR_COST": {"열배관": {"일반": {"PAUT_300A 이상": 65200}, "야간": {}}},
                        "CONTRACT_QTY": {"열배관": {"일반": {"PAUT_300A 이상": 129}, "야간": {}}},
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            parsed = {
                "expected_quantities": {"PAUT_300A이상": "250", "PAUT_300A이상-야간": "650"},
                "material_cost": {"PAUT_300A 이상": 40000},
                "labor_cost_day": {"PAUT_300A 이상": 72000},
                "labor_cost_night": {"PAUT_300A 이상": 108000},
            }
            updated = apply_billing_config_update(cfg, parsed)
            self.assertEqual(updated["CUSTOM_SETTING"], "keep-me")
            self.assertEqual(updated["MATERIAL_COST"]["PAUT_300A 이상"], 40000)
            self.assertEqual(updated["MATERIAL_COST"]["PT_PT"], 1177)
            self.assertEqual(updated["LABOR_COST"]["열배관"]["일반"]["PAUT_300A 이상"], 72000)
            self.assertEqual(updated["LABOR_COST"]["열배관"]["야간"]["PAUT_300A 이상"], 108000)
            self.assertEqual(updated["CONTRACT_QTY"]["열배관"]["일반"]["PAUT_300A 이상"], 250)
            self.assertEqual(updated["CONTRACT_QTY"]["열배관"]["야간"]["PAUT_300A 이상"], 650)
            self.assertTrue((Path(tmp) / "config.json.bak").exists())


if __name__ == "__main__":
    unittest.main()

