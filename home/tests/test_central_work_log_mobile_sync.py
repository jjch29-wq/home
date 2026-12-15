"""Tests for PC daily work log -> GAS WorkLogSync mobile synchronization."""
import json
from pathlib import Path
import sys
import unittest
from unittest.mock import MagicMock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src import sync_google_sheet


class CentralWorkLogMobileSyncTests(unittest.TestCase):
    def test_build_work_log_sync_records_extracts_section_line_and_totals(self):
        day_data = {
            "ndt_results": [
                {
                    "업체": "다림건설(주)",
                    "구간": "Sec.07",
                    "라인번호": "JA2026-017-007-0-1-350A",
                    "검사방법": "MT",
                    "근무구분": "주간",
                    "규격": "",
                    "Joint No.": "J-01",
                },
                {
                    "업체": "다림건설(주)",
                    "구간": "Sec.07",
                    "라인번호": "JA2026-017-007-0-1-350A",
                    "검사방법": "MT",
                    "근무구분": "주간",
                    "규격": "",
                    "Joint No.": "J-02",
                },
                {
                    "업체": "GS네오텍",
                    "구간": "Sec.09",
                    "라인번호": "JA2026-019-001-0-1-100A",
                    "검사방법": "RT",
                    "근무구분": "야간",
                    "규격": '3 1/3 X 12"',
                    "RT_OR": "4",
                },
            ]
        }

        records = sync_google_sheet.build_work_log_sync_records("2026-12-15", day_data)
        self.assertEqual(len(records), 2)

        mt_rec = next(r for r in records if r["ndt_type"] == "MT")
        self.assertEqual(mt_rec["date"], "2026-12-15")
        self.assertEqual(mt_rec["company"], "다림건설(주)")
        self.assertEqual(mt_rec["section"], "Sec.07")
        self.assertEqual(mt_rec["line_no"], "JA2026-017-007-0-1-350A")
        self.assertAlmostEqual(mt_rec["qty"], 2.2344, places=4)
        self.assertGreater(mt_rec["subtotal"], 0)

        rt_rec = next(r for r in records if r["ndt_type"] == "RT")
        self.assertEqual(rt_rec["section"], "Sec.09")
        self.assertEqual(rt_rec["line_no"], "JA2026-019-001-0-1-100A")
        self.assertEqual(rt_rec["work_time"], "야간")
        self.assertEqual(rt_rec["qty"], 4.0)
        self.assertEqual(rt_rec["unit"], "매")

    def test_push_work_log_blocked_in_dev_and_posts_in_prod(self):
        day_data = {
            "ndt_results": [
                {"업체": "다림건설(주)", "구간": "Sec.07", "라인번호": "L-350A", "검사방법": "MT", "근무구분": "주간"}
            ]
        }
        with patch.object(sync_google_sheet, "is_development", return_value=True), \
             patch("urllib.request.urlopen") as mock_dev_open:
            res = sync_google_sheet.push_work_log_to_web_app("2026-12-15", day_data, web_app_url="https://example.test/exec")
            self.assertTrue(res.get("disabled"))
            mock_dev_open.assert_not_called()

        fake_resp = MagicMock()
        fake_resp.__enter__.return_value = fake_resp
        fake_resp.read.return_value = json.dumps({"status": "success", "date": "2026-12-15", "synced": 1}).encode("utf-8")

        with patch.object(sync_google_sheet, "is_development", return_value=False), \
             patch("urllib.request.urlopen", return_value=fake_resp) as mock_open:
            res = sync_google_sheet.push_work_log_to_web_app("2026-12-15", day_data, web_app_url="https://example.test/exec")
            self.assertEqual(res["status"], "success")
            req_obj = mock_open.call_args[0][0]
            sent = json.loads(req_obj.data.decode("utf-8"))
            self.assertEqual(sent["action"], "sync_work_log")
            self.assertEqual(sent["date"], "2026-12-15")
            self.assertEqual(sent["records"][0]["section"], "Sec.07")
            self.assertEqual(sent["records"][0]["line_no"], "L-350A")

    def test_packaged_gas_contains_work_log_sync_and_merge_logic(self):
        root = Path(__file__).resolve().parents[2]
        code_gs = (root / "outputs/central-mobile-gas/Code.gs").read_text(encoding="utf-8")
        self.assertIn("function syncWorkLogRecords(payload)", code_gs)
        self.assertIn("function readWorkLogSyncRecords(targetDate)", code_gs)
        self.assertIn("action === 'sync_work_log'", code_gs)
        self.assertIn("isNonLineLabel", code_gs)


if __name__ == "__main__":
    unittest.main()

