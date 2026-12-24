"""Tests for Central site externalized reference data (welders & expected quantities)."""

import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.reference_data import (
    DEFAULT_CONTRACT_INFO,
    DEFAULT_EXPECTED_QUANTITIES,
    DEFAULT_SUPERSEDED_WELDER_IDS,
    DEFAULT_WELDER_NAMES,
    get_contract_info,
    get_expected_quantities,
    get_expected_quantities_by_pair,
    get_superseded_welder_ids,
    get_welder_names,
    load_reference_data,
    reference_data_path,
    save_reference_data,
)
from site_apps.central.src.services.monthly_report_manager import MonthlyReportManager


class CentralReferenceDataTest(unittest.TestCase):
    def test_defaults_when_file_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            history = Path(tmp) / "daily_work_history.json"
            data = load_reference_data(history_path=history)
            self.assertEqual(data["welders"], DEFAULT_WELDER_NAMES)
            self.assertEqual(
                set(data["superseded_welder_ids"]),
                set(DEFAULT_SUPERSEDED_WELDER_IDS),
            )
            self.assertEqual(data["expected_quantities"], DEFAULT_EXPECTED_QUANTITIES)

    def test_save_reload_and_auto_subtotal_recalculation(self):
        with tempfile.TemporaryDirectory() as tmp:
            history = Path(tmp) / "daily_work_history.json"
            welders = dict(DEFAULT_WELDER_NAMES)
            welders["W-2026-A-99"] = "홍길동"
            expected = dict(DEFAULT_EXPECTED_QUANTITIES)
            expected["PAUT_300A이상"] = "200"  # +71 over 129 -> PAUT_소계 768 + 71 = 839
            expected["RT_150A~100A"] = "300"   # +7 over 293 -> RT_소계 490 + 7 = 497

            saved = save_reference_data(
                {
                    "welders": welders,
                    "superseded_welder_ids": ["W-2023-A-25", "W-2024-A-03"],
                    "expected_quantities": expected,
                },
                history_path=history,
            )
            self.assertEqual(saved["expected_quantities"]["PAUT_소계"], "839")
            self.assertEqual(saved["expected_quantities"]["RT_소계"], "497")
            self.assertTrue(reference_data_path(history).exists())

            self.assertEqual(get_welder_names(history_path=history)["W-2026-A-99"], "홍길동")
            self.assertIn("W-2024-A-03", get_superseded_welder_ids(history_path=history))
            self.assertEqual(
                get_expected_quantities(history_path=history)["PAUT_소계"], "839"
            )
            self.assertEqual(
                get_expected_quantities_by_pair(history_path=history)[("RT", "소계")],
                "497",
            )

    def test_corrupt_json_recovers_from_backup(self):
        with tempfile.TemporaryDirectory() as tmp:
            history = Path(tmp) / "daily_work_history.json"
            target = reference_data_path(history)

            # First save creates target; second save creates .bak of first version
            w1 = dict(DEFAULT_WELDER_NAMES)
            w1["W-2026-A-77"] = "김백업"
            save_reference_data({"welders": w1}, history_path=history)

            w2 = dict(w1)
            w2["W-2026-A-78"] = "이최신"
            save_reference_data({"welders": w2}, history_path=history)

            # Corrupt main file
            target.write_text("{broken json", encoding="utf-8")

            recovered = load_reference_data(history_path=history)
            self.assertEqual(recovered["welders"]["W-2026-A-77"], "김백업")
            # Main file should be repaired as well
            reloaded = json.loads(target.read_text(encoding="utf-8"))
            self.assertEqual(reloaded["welders"]["W-2026-A-77"], "김백업")

    def test_monthly_report_manager_keeps_class_defaults(self):
        self.assertEqual(MonthlyReportManager.WELDER_NAMES, DEFAULT_WELDER_NAMES)
        self.assertEqual(
            MonthlyReportManager.SUPERSEDED_WELDER_IDS,
            DEFAULT_SUPERSEDED_WELDER_IDS,
        )

    def test_contract_info_defaults_and_override(self):
        with tempfile.TemporaryDirectory() as tmp:
            history = Path(tmp) / "daily_work_history.json"
            self.assertEqual(get_contract_info(history_path=history), DEFAULT_CONTRACT_INFO)

            save_reference_data(
                {
                    "contract_info": {
                        "contract_name": "2027년 강남지사 열수송관 비파괴검사용역 단가계약",
                        "branch_name": "강남지사",
                        "client_name": "한국지역난방공사",
                        "doc_num": "월간용역진도보고서 02호",
                    }
                },
                history_path=history,
            )
            loaded = get_contract_info(history_path=history)
            self.assertEqual(loaded["branch_name"], "강남지사")
            self.assertEqual(loaded["doc_num"], "월간용역진도보고서 02호")
            self.assertIn("2027년 강남지사", loaded["contract_name"])


if __name__ == "__main__":
    unittest.main()

