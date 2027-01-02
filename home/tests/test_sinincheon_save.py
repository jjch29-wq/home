import os
import subprocess
import sys
import tempfile
import unittest
from zipfile import BadZipFile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch, Mock

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from site_apps.central.src import site_profile
from site_apps.central.src.services import data_loader, inventory_backup
from site_apps.central.src.services.sinincheon_save import OperationsSave
from site_apps.central.src.services.workbook_lock import workbook_writer
from site_apps.central.src.services import recovery_history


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

    def assert_invalid(self, message):
        before = self.inv.read_bytes(), self.ops.read_bytes()
        self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertIn(message, self.host.show_error_dialog.call_args.args[1])
        self.assertEqual(before, (self.inv.read_bytes(), self.ops.read_bytes()))
        self.assertFalse(OperationsSave(self.ops, None).journal.exists())

    def test_duplicate_normalized_material_id(self):
        row = self.host.materials_df.assign(MaterialID="01")
        self.host.materials_df = pd.concat([self.host.materials_df, row])
        self.assert_invalid("자재 3행 · 자재 ID 중복")

    def test_missing_transaction_fields(self):
        self.host.transactions_df = pd.DataFrame([dict(Date=None, MaterialID=None, Type=" ", Quantity="bad")])
        self.assert_invalid("수량 누락")
        self.assertIn("입출고 구분 누락", self.host.show_error_dialog.call_args.args[1])

    def test_blank_transaction_quantity_is_not_zero(self):
        cols = ["Date", "MaterialID", "Type", "Quantity", "Site", "Note", "User",
                "차량번호", "주행거리", "차량점검", "차량비고"]
        rows = pd.DataFrame([dict(Date="2026-12-02", MaterialID=1, Type="IN", Quantity=q)
                             for q in (None, 0)], columns=cols)
        with pd.ExcelWriter(self.inv, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
            rows.to_excel(writer, sheet_name="Transactions", index=False)
        data_loader.load_data_impl(self.host)
        self.assertIn("입출고 2행 · 수량 누락", self.host.show_error_dialog.call_args.args[1])
        self.assertTrue(pd.isna(self.host.transactions_df.loc[0, "Quantity"]))
        self.assertEqual(self.host.transactions_df.loc[1, "Quantity"], 0)

    def test_missing_daily_fields(self):
        self.host.daily_usage_df = self.host.daily_usage_df.assign(Date="2026-02-30", Site=" ")
        self.assert_invalid("날짜 누락")
        self.assertIn("현장 누락", self.host.show_error_dialog.call_args.args[1])

    def test_repeated_daily_work(self):
        daily = self.host.daily_usage_df
        self.host.daily_usage_df = pd.concat([daily, daily], ignore_index=True)
        self.assert_invalid("중복 기록")
        self.host.daily_usage_df.loc[1, "EntryTime"] += pd.Timedelta(seconds=1)
        self.assertTrue(data_loader.save_data_impl(self.host))

    def test_existing_issue_can_be_fixed_but_not_reintroduced(self):
        daily = self.host.daily_usage_df.assign(Site=" ")
        daily.to_excel(self.ops, sheet_name="DailyUsage", index=False)
        data_loader.load_data_impl(self.host)
        self.assertIn("현장 누락", self.host.show_error_dialog.call_args.args[1])
        self.host.daily_usage_df.loc[0, "Note"] = "UT"
        self.assertTrue(data_loader.save_data_impl(self.host))
        self.host.daily_usage_df.loc[0, "Site"] = "1CC"
        self.assertTrue(data_loader.save_data_impl(self.host))
        self.host.daily_usage_df.loc[0, "Site"] = ""
        self.assert_invalid("현장 누락")

    def test_history_isolated_bounded_and_redacted(self):
        recovery_history.record(self.host, "검사", ValueError("private row"))
        path = next((self.ops.parent / "recovery_history").glob("*.jsonl"))
        self.assertNotIn("private row", path.read_text(encoding="utf-8"))
        with path.open("ab") as stream:
            stream.write(b"broken\n")
        recovery_history.record(SimpleNamespace(), "other profile")
        self.host.daily_usage_df.loc[0, "Site"] = ""
        self.assert_invalid("현장 누락")
        rows = recovery_history.recent(self.ops)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0][1:], ["자료 저장 실패", "validate-rows", "ValueError"])
        self.assertEqual(recovery_history.recent(self.ops, 1), rows[:1])

    def test_history_failure_does_not_break_recovery(self):
        self.interrupt_save()
        with patch.object(recovery_history, "operations", side_effect=OSError("busy")):
            data_loader.load_data_impl(self.host)
        self.assertEqual(self.ops.read_bytes(), self.original)
        self.assertFalse(self.host._inventory_load_failed)

    def test_pending_defers_manual_restore_and_records_recovery(self):
        from site_apps.central.src.views import inventory_backup as view
        self.interrupt_save()
        marker = self.ops.parent / "reservation.txt"
        marker.write_text("backup.xlsx")
        with patch.object(view, "request_file", return_value=marker), patch.object(view, "messagebox"):
            self.assertFalse(view.startup_restore(None, self.inv, app=self.host))
        self.assertTrue(marker.exists())
        data_loader.load_data_impl(self.host)
        self.assertEqual(recovery_history.recent(self.ops)[0][1], "미완료 저장 자동 복구 완료")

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

    def interrupt_save(self, completed=False):
        self.host.materials_df.loc[0, "수량"] = 99
        replace = os.replace

        def interrupt(src, dst):
            if Path(dst) == self.inv:
                if completed:
                    replace(src, dst)
                raise SystemExit
            replace(src, dst)

        with patch.object(os, "replace", interrupt), self.assertRaises(SystemExit):
            data_loader.save_data_impl(self.host)
        self.assertNotEqual(self.ops.read_bytes(), self.original)
        return OperationsSave(self.ops, None).journal

    def test_restart_after_partial_save(self):
        before = self.inv.read_bytes()
        journal = self.interrupt_save()
        interrupted = self.ops.read_bytes()
        data_loader.load_data_impl(self.host)
        self.assertFalse(journal.exists())
        self.assertEqual(self.ops.read_bytes(), self.original)
        self.assertEqual(self.inv.read_bytes(), before)
        rescue = next(p for p in inventory_backup.versions(self.ops, include_rescue=True)
                      if p.name.startswith("before_restore_"))
        self.assertEqual(rescue.read_bytes(), interrupted)
        self.assertTrue(data_loader.save_data_impl(self.host))

    def test_damaged_backup_blocks_recovery(self):
        journal = self.interrupt_save()
        interrupted = self.ops.read_bytes()
        inventory_backup.versions(self.ops)[0].write_bytes(b"damaged")
        data_loader.load_data_impl(self.host)
        self.assertTrue(self.host._inventory_load_failed)
        self.assertTrue(journal.exists())
        self.assertEqual(self.ops.read_bytes(), interrupted)

    def test_exact_rescue_can_replace_bad_snapshot(self):
        journal = self.interrupt_save()
        inventory_backup.versions(self.ops)[0].write_bytes(b"damaged")
        inventory_backup.rescue_copy(self.ops, self.original)
        data_loader.load_data_impl(self.host)
        self.assertFalse(journal.exists())
        self.assertEqual(self.ops.read_bytes(), self.original)

    def test_valid_hash_does_not_allow_wrong_workbook(self):
        for raw in (self.inv.read_bytes(), b"invalid"):
            path = inventory_backup.snapshot(self.ops, raw)
            with self.assertRaises((ValueError, BadZipFile)):
                inventory_backup.preview(self.ops, path, operations=True)
        pd.DataFrame([dict(Note="missing columns")]).to_excel(self.ops, sheet_name="DailyUsage")
        path = inventory_backup.snapshot(self.ops, self.ops.read_bytes())
        with self.assertRaisesRegex(ValueError, "현장"):
            inventory_backup.preview(self.ops, path, operations=True)

    def test_corrupt_rescue_aborts_inventory_restore(self):
        live = self.inv.read_bytes()
        backup = inventory_backup.snapshot(self.inv, live)
        self.inv.write_bytes(b"current")
        publish = inventory_backup._publish

        def damage(path, raw, *args):
            publish(path, raw, *args)
            if path.name.startswith("before_restore_"):
                path.write_bytes(b"truncated")

        with patch.object(inventory_backup, "_publish", damage):
            with self.assertRaisesRegex(ValueError, "사본"):
                inventory_backup.restore(self.inv, backup, live, b"current")
        self.assertEqual(self.inv.read_bytes(), b"current")

    def test_restart_after_both_replacements(self):
        journal = self.interrupt_save(completed=True)
        saved = self.ops.read_bytes(), self.inv.read_bytes()
        data_loader.load_data_impl(self.host)
        self.host.show_error_dialog.assert_not_called()
        self.assertFalse(journal.exists())
        self.assertEqual(saved, (self.ops.read_bytes(), self.inv.read_bytes()))

    def test_restart_external_change_blocks_save(self):
        journal = self.interrupt_save()
        self.ops.write_bytes(b"external")
        data_loader.load_data_impl(self.host)
        self.assertTrue(self.host._inventory_load_failed)
        self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertTrue(journal.exists())
        self.assertEqual(self.ops.read_bytes(), b"external")

    def test_error_after_inventory_replacement(self):
        self.host.materials_df.loc[0, "수량"] = 99
        replace = os.replace

        def lost_reply(src, dst):
            replace(src, dst)
            if Path(dst) == self.inv:
                raise OSError("lost reply")

        with patch.object(os, "replace", lost_reply):
            self.assertFalse(data_loader.save_data_impl(self.host))
        self.assertTrue(self.host._inventory_load_failed)
        data_loader.load_data_impl(self.host)
        self.assertFalse(self.host._inventory_load_failed)
        self.assertEqual(self.host.daily_usage_df.loc[0, "Note"], "PT")
        self.assertEqual(self.host.materials_df.loc[0, "수량"], 99)

    def test_cross_process_writer_exclusion(self):
        probe = """
import sys
sys.path.insert(0, sys.argv[1])
from site_apps.central.src.services.workbook_lock import workbook_writer
try:
    with workbook_writer(sys.argv[2]):
        pass
except RuntimeError:
    sys.exit(23)
"""
        def attempt():
            return subprocess.run([sys.executable, "-B", "-c", probe,
                                   str(Path(__file__).resolve().parents[1] / "src"),
                                   str(self.inv)], timeout=15).returncode
        with workbook_writer(self.inv):
            self.assertEqual(attempt(), 23)
        self.assertEqual(attempt(), 0)

    def test_busy_either_file_preserves_edits_and_releases_locks(self):
        self.host.materials_df.loc[0, "수량"] = 99
        before = self.inv.read_bytes()
        for target in (self.inv, self.ops):
            with workbook_writer(target):
                self.assertFalse(data_loader.save_data_impl(self.host))
                self.assertIn("잠금", self.host.show_error_dialog.call_args.args[1])
                self.assertEqual(self.inv.read_bytes(), before)
                self.assertEqual(self.ops.read_bytes(), self.original)
                self.assertEqual(self.host.materials_df.loc[0, "수량"], 99)
        self.assertTrue(data_loader.save_data_impl(self.host))

    def test_restore_cannot_bypass_active_writer(self):
        before = self.inv.read_bytes()
        backup = inventory_backup.snapshot(self.inv, before)
        with workbook_writer(self.inv), self.assertRaisesRegex(RuntimeError, "잠금"):
            inventory_backup.restore(self.inv, backup, before, before)
        self.assertEqual(self.inv.read_bytes(), before)
        self.assertEqual(inventory_backup.versions(self.inv, include_rescue=True), [backup])

    def test_recovery_waits_for_inventory_writer(self):
        journal = self.interrupt_save()
        interrupted = self.ops.read_bytes()
        with workbook_writer(self.inv), self.assertRaisesRegex(RuntimeError, "잠금"):
            OperationsSave(self.ops, None).recover(self.inv)
        self.assertTrue(journal.exists())
        self.assertEqual(self.ops.read_bytes(), interrupted)
        self.assertTrue(OperationsSave(self.ops, None).recover(self.inv))

    def test_busy(self):
        def check_released(*args):
            with workbook_writer(self.inv), workbook_writer(self.ops):
                pass
        self.host.show_error_dialog.side_effect = check_released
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
