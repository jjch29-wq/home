from pathlib import Path
from types import SimpleNamespace
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.reports.ndt_report_runners import report_worker_choices
from site_apps.central.src.services.report_inspection import inspector_name


class ReportWorkerChoiceTests(unittest.TestCase):
    def test_uses_active_site_workers_and_removes_blanks_and_duplicates(self):
        app = SimpleNamespace(users=[" 주진철 ", "", "권인경", "주진철", None])

        self.assertEqual(report_worker_choices(app), ("주진철", "권인경"))

    def test_handles_missing_app(self):
        self.assertEqual(report_worker_choices(None), ())

    def test_report_name_removes_worker_rank(self):
        self.assertEqual(inspector_name("부장 주진철"), "주진철")
        self.assertEqual(inspector_name("권인경 차장"), "권인경")
        self.assertEqual(inspector_name("박상태"), "박상태")


if __name__ == "__main__":
    unittest.main()
