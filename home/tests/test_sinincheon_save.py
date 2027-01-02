import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch, Mock

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from site_apps.central.src import site_profile
from site_apps.central.src.services import data_loader, inventory_backup
from site_apps.central.src.services.sinincheon_save import OperationsSave


class PowerSaveTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        self.inv = root / "Material_Inventory.xlsx"
        self.ops = root / "Operations_Data.xlsx"
        env = patch.dict(os.environ, PMI_SININCHEON_REPORT_DATA_DIR=str(root))
        env.start()
        self.addCleanup(env.stop)
        with pd.ExcelWriter(self.inv, engine="openpyxl") as writer:
            pd.DataFrame([dict(MaterialID=1, 품목명="필름", 모델명="MX125", 수량=100, Active=1)]).to_excel(writer, sheet_name="Materials", index=False)
            pd.DataFrame(columns=["Date", "MaterialID", "Type", "Quantity", "Site"]).to_excel(writer, sheet_name="Transactions", index=False)
            pd.DataFrame([dict(Rate=20)]).to_excel(writer, sheet_name="Settings", index=False)
        with pd.ExcelWriter(self.ops, engine="openpyxl") as writer:
            pd.DataFrame([dict(Date="2026-12-02", MaterialID=1, Usage=1, Site="1CC", Note="MT", EntryTime="2026-12-02 09:00:00")]).to_excel(writer, sheet_name="DailyUsage", index=False)
            pd.DataFrame([dict(Rate=42)]).to_excel(writer, sheet_name="Settings", index=False)
        self.original = self.ops.read_bytes()
        self.host = h = SimpleNamespace(
            site_profile=site_profile.load_site_profile("sinincheon"), db_path=str(self.inv),
            _sync_dataframe_schema=lambda df, name: df, extract_sn_from_model=lambda m, s: (m, s),
            show_error_dialog=Mock(), refresh_inquiry_filters=Mock(), save_data=Mock())
        data_loader.load_data_impl(h)
        h.show_error_dialog.assert_not_called()
        h.save_data.assert_not_called()
        h.daily_usage_df.loc[0, "Note"] = "PT"

    def test_daily_only(self):
        before = self.inv.read_bytes()
        self.assertTrue(data_loader.save_data_impl(self.host), self.host.show_error_dialog.call_args)
        self.assertEqual(self.inv.read_bytes(), before)
        self.assertEqual(inventory_backup.versions(self.ops)[0].read_bytes(), self.original)
        self.assertEqual(pd.read_excel(self.ops, "Settings").Rate[0], 42)
        self.assertEqual(pd.read_excel(self.ops, "DailyUsage").Note[0], "PT")
        self.assertTrue(data_loader.save_data_impl(self.host))

    def test_rollback(self):
        self.host.materials_df.loc[0, "수량"] = 99
        replace = os.replace
        before = self.inv.read_bytes()
        attempted = []
        def fail(src, dst):
            if Path(dst) == self.inv:
                attempted.append(True)
                raise PermissionError("busy")
            replace(src, dst)
        with patch.object(os, "replace", fail):
            self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertTrue(attempted)
        self.assertEqual(self.ops.read_bytes(), self.original)
        self.assertEqual(self.inv.read_bytes(), before)
        self.assertTrue(data_loader.save_data_impl(self.host))
        self.assertEqual(pd.read_excel(self.inv, "Settings").Rate[0], 20)

    def test_busy(self):
        lease = OperationsSave(self.ops, None).lease.acquire()
        try:
            self.assertFalse(data_loader.save_data_impl(self.host))
            self.assertTrue(lease.refresh())
            self.assertEqual(self.ops.read_bytes(), self.original)
        finally:
            lease.release()

    def test_changed_during_backup(self):
        def change(*args):
            self.ops.write_bytes(b"newer")
        with patch("site_apps.central.src.services.sinincheon_save.snapshot", change):
            self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertEqual(self.ops.read_bytes(), b"newer")

    def test_backup_failure(self):
        with patch("site_apps.central.src.services.sinincheon_save.snapshot", side_effect=OSError):
            self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertEqual(self.ops.read_bytes(), self.original)

    def test_missing_daily(self):
        pd.DataFrame().to_excel(self.ops, sheet_name="Budget")
        before = self.ops.read_bytes()
        data_loader.load_data_impl(self.host)
        self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertEqual(self.ops.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
