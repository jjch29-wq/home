from pathlib import Path
import sys
import tempfile
import tkinter as tk
from tkinter import ttk
import unittest
from unittest.mock import patch

from openpyxl import Workbook
from tkcalendar import DateEntry


sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src import site_profile
from site_apps.central.src.services.client_contract_store import (
    load_client_contract_store,
    upsert_client,
    upsert_contract,
)
from site_apps.central.src.services.work_history_rates import read_work_history, read_work_history_for_clients
from site_apps.central.src.views.client_contract_tab import ClientContractTab
from site_apps.central.src.views.daily_contract_rates import daily_contracts


def _collect_widgets(widget, cls):
    found = [widget] if isinstance(widget, cls) else []
    for child in widget.winfo_children():
        found.extend(_collect_widgets(child, cls))
    return found


def _find_button(widget, text):
    for btn in _collect_widgets(widget, ttk.Button):
        if str(btn.cget("text")) == text:
            return btn
    return None


class WorkHistoryRateTests(unittest.TestCase):
    def test_bulk_reader_groups_registered_clients_and_prefers_exact_name(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp, "work-history.xlsx")
            workbook = Workbook()
            sheet = workbook.active
            sheet.append([
                "일자", "거래처", "공사명", "품명", "검사내역",
                "검사방법", "필름규격", "단위", "단가", "출장비",
            ])
            sheet.append([
                "2026-11-24", "(주)함감속기제작소", "감속기", "GEAR", "D200",
                "MT", "", "EA", 22000, 100000,
            ])
            sheet.append([
                "2026-11-25", "경성기공", "U-JOINT", "U-JOINT", "D300",
                "MT", "", "EA", 30000, 120000,
            ])
            sheet.append([
                "2026-11-26", "미등록업체", "기타", "SHAFT", "",
                "PT", "", "EA", 99999, 50000,
            ])
            workbook.save(path)

            grouped = read_work_history_for_clients(path, [
                {"client_id": "short", "name": "함감속기"},
                {"client_id": "full", "name": "함감속기제작소"},
                {"client_id": "ks", "name": "경성기공"},
            ])

        self.assertEqual(set(grouped), {"full", "ks"})
        self.assertEqual(grouped["full"]["candidates"][0]["price"], 22000)
        self.assertEqual(grouped["full"]["trip"]["fees"], [(100000, 1)])
        self.assertEqual(grouped["ks"]["candidates"][0]["item"], "U-JOINT")

    def test_short_managed_name_matches_full_manufacturer_name(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp, "work-history.xlsx")
            workbook = Workbook()
            sheet = workbook.active
            sheet.append([
                "일자", "거래처", "공사명", "품명", "검사내역",
                "검사방법", "필름규격", "단위", "단가", "출장비",
            ])
            sheet.append([
                "2026-11-24", "(주)함감속기제작소", "", "GEAR", "D200~D400",
                "MT", "", "EA", 22000, 100000,
            ])
            sheet.append([
                "2026-11-24", "제일감속기(주)", "", "OTHER", "D200~D400",
                "MT", "", "EA", 99999, 100000,
            ])
            workbook.save(path)

            rates, trip = read_work_history(path, "함감속기")

        self.assertEqual(len(rates), 1)
        self.assertEqual(rates[0]["item"], "GEAR")
        self.assertEqual(rates[0]["price"], 22000)
        self.assertEqual(trip["fees"], [(100000, 1)])

    def test_daily_contract_lookup_uses_manufacturer_alias(self):
        class Value:
            def get(self):
                return "함감속기"

        class Day:
            @staticmethod
            def isoformat():
                return "2026-12-17"

        class DateEntryStub:
            @staticmethod
            def get_date():
                return Day()

        class App:
            cb_daily_company = Value()
            ent_daily_date = DateEntryStub()
            site_profile = object()

        store = {
            "clients": [
                {"client_id": "ham", "name": "(주)함감속기제작소"},
                {"client_id": "other", "name": "제일감속기(주)"},
            ],
            "contracts": [
                {
                    "contract_id": "valid",
                    "client_id": "ham",
                    "start_date": "2026-01-01",
                    "end_date": "2026-12-31",
                    "rate_items": [{"method": "MT", "unit_price": 22000}],
                },
                {
                    "contract_id": "other",
                    "client_id": "other",
                    "start_date": "2026-01-01",
                    "end_date": "2026-12-31",
                    "rate_items": [{"method": "MT", "unit_price": 99999}],
                },
            ],
        }

        with patch(
            "site_apps.central.src.views.daily_contract_rates.load_client_contract_store",
            return_value=store,
        ):
            contracts = daily_contracts(App())

        self.assertEqual([contract["contract_id"] for contract in contracts], ["valid"])

    def test_daily_contract_lookup_handles_duplicate_short_and_full_client_entries(self):
        class Value:
            def __init__(self, text):
                self._text = text

            def get(self):
                return self._text

        class Day:
            @staticmethod
            def isoformat():
                return "2026-12-17"

        class DateEntryStub:
            @staticmethod
            def get_date():
                return Day()

        store = {
            "clients": [
                {"client_id": "ham-full", "name": "함감속기제작소"},
                {"client_id": "ham-short", "name": "함감속기"},
                {"client_id": "other", "name": "제일감속기(주)"},
            ],
            "contracts": [
                {
                    "contract_id": "ctr-short",
                    "client_id": "ham-short",
                    "start_date": "2026-12-17",
                    "end_date": "2027-12-16",
                    "rate_items": [{"method": "MT", "unit_price": 13000}],
                },
                {
                    "contract_id": "ctr-full",
                    "client_id": "ham-full",
                    "start_date": "2026-12-17",
                    "end_date": "2028-12-15",
                    "rate_items": [{"method": "MT", "unit_price": 22000}],
                },
                {
                    "contract_id": "ctr-other",
                    "client_id": "other",
                    "start_date": "2026-01-01",
                    "end_date": "2026-12-31",
                    "rate_items": [{"method": "MT", "unit_price": 99999}],
                },
            ],
        }

        class App:
            ent_daily_date = DateEntryStub()
            site_profile = object()

            def __init__(self, company):
                self.cb_daily_company = Value(company)

        with patch(
            "site_apps.central.src.views.daily_contract_rates.load_client_contract_store",
            return_value=store,
        ):
            full_first = daily_contracts(App("함감속기제작소"))
            short_first = daily_contracts(App("함감속기"))

        self.assertEqual([c["contract_id"] for c in full_first], ["ctr-full", "ctr-short"])
        self.assertEqual([c["contract_id"] for c in short_first], ["ctr-short", "ctr-full"])

    def test_contract_dialog_preserves_saved_and_cleared_dates(self):
        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile("date_test", "날짜 테스트", site_type="smb_general")
                cli = upsert_client({"name": "함감속기제작소"}, profile=prof)
                saved = upsert_contract(
                    {
                        "client_id": cli["client_id"],
                        "contract_name": "추천 단가",
                        "contract_type": "per_job",
                        "start_date": "2026-12-17",
                        "end_date": "2028-12-07",
                    },
                    profile=prof,
                )

                root = tk.Tk()
                root.withdraw()
                try:
                    class DummyApp:
                        site_profile = prof
                        companies = []

                    tab = ClientContractTab(root, main_app=DummyApp())
                    tab._open_contract_dialog(tab._contracts_by_id[saved["contract_id"]])
                    dialogs = [w for w in tab.winfo_children() if isinstance(w, tk.Toplevel)]
                    self.assertEqual(len(dialogs), 1)
                    dlg = dialogs[0]
                    pickers = _collect_widgets(dlg, DateEntry)
                    self.assertEqual([p.get() for p in pickers], ["2026-12-17", "2028-12-07"])

                    # Clear end_date directly in the editable picker and save -> must stay empty
                    self.assertFalse([b for b in _collect_widgets(dlg, ttk.Button)
                                      if str(b.cget("text")) == "지우기"])
                    pickers[1].delete(0, "end")
                    pickers[1].event_generate("<FocusOut>")
                    self.assertEqual(pickers[1].get(), "")
                    _find_button(dlg, "계약 저장").invoke()

                    reloaded = load_client_contract_store(prof)["contracts"][0]
                    self.assertEqual(reloaded["start_date"], "2026-12-17")
                    self.assertEqual(reloaded["end_date"], "")

                    # Re-opening with empty end_date must keep end_date empty
                    tab._open_contract_dialog(tab._contracts_by_id[saved["contract_id"]])
                    dlg2 = [w for w in tab.winfo_children() if isinstance(w, tk.Toplevel)][0]
                    pickers2 = _collect_widgets(dlg2, DateEntry)
                    self.assertEqual([p.get() for p in pickers2], ["2026-12-17", ""])
                    dlg2.destroy()
                finally:
                    root.destroy()

    def test_work_history_preview_keeps_action_buttons_within_window(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = Path(tmp, "work-history.xlsx")
            workbook = Workbook()
            sheet = workbook.active
            sheet.append([
                "일자", "거래처", "공사명", "품명", "검사내역",
                "검사방법", "필름규격", "단위", "단가", "출장비",
            ])
            for idx in range(20):
                sheet.append([
                    "2026-11-24", "(주)함감속기제작소", "", f"PINION-{idx}", "D200 이하",
                    "MT", "", "EA", 13000, 100000,
                ])
            workbook.save(xlsx_path)

            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile("preview_test", "미리보기 테스트", site_type="smb_general")
                root = tk.Tk()
                root.withdraw()
                try:
                    class DummyApp:
                        site_profile = prof
                        companies = []

                    tab = ClientContractTab(root, main_app=DummyApp())
                    rate_text = tk.Text(root)
                    trip_var = tk.StringVar(value="0")

                    captured = {}

                    def inspect_and_close(preview):
                        preview.update_idletasks()
                        preview.update()
                        add_btn = _find_button(preview, "선택 항목 추가")
                        cancel_btn = _find_button(preview, "취소")
                        captured["add_found"] = add_btn is not None
                        captured["cancel_found"] = cancel_btn is not None
                        if add_btn is not None:
                            btn_bottom = add_btn.winfo_rooty() + add_btn.winfo_height()
                            win_bottom = preview.winfo_rooty() + preview.winfo_height()
                            captured["fits_vertically"] = (
                                add_btn.winfo_height() > 0 and btn_bottom <= win_bottom
                            )
                        preview.destroy()

                    with (
                        patch("tkinter.filedialog.askopenfilename", return_value=str(xlsx_path)),
                        patch.object(tk.Toplevel, "wait_visibility", lambda self: None),
                        patch.object(tk.Toplevel, "grab_set", lambda self: None),
                        patch.object(tk.Misc, "wait_window", side_effect=lambda win: inspect_and_close(win)),
                    ):
                        tab._preview_work_history_rates(root, "함감속기", rate_text, trip_var)

                    self.assertTrue(captured.get("add_found"))
                    self.assertTrue(captured.get("cancel_found"))
                    self.assertTrue(captured.get("fits_vertically"))
                finally:
                    root.destroy()

    def test_normalize_inventory_headers_merges_compact_and_spaced_rtk_columns(self):
        import pandas as pd
        from site_apps.central.src.services.data_loader import normalize_inventory_headers

        raw = pd.DataFrame([
            {"Site": "나라삼양감속기", "RTK_코드적용부적합": 2.0, "수량": 1, "RTK_코드적용 부적합": float("nan")},
            {"Site": "함감속기제작소", "RTK_코드적용부적합": float("nan"), "수량": 1, "RTK_코드적용 부적합": 0.0},
        ])
        normalized = normalize_inventory_headers(raw)
        self.assertTrue(normalized.columns.is_unique)
        self.assertIn("RTK_코드적용 부적합", normalized.columns)
        self.assertNotIn("RTK_코드적용부적합", normalized.columns)
        self.assertEqual(list(normalized["RTK_코드적용 부적합"]), [2.0, 0.0])

        appended = pd.concat(
            [normalized, pd.DataFrame([{"Site": "함감속기", "RTK_코드적용 부적합": 1.0}])],
            ignore_index=True,
        )
        self.assertEqual(len(appended), 3)
        self.assertEqual(list(appended["RTK_코드적용 부적합"]), [2.0, 0.0, 1.0])

    def test_smb_daily_report_prefers_daily_usage_inspection_item_over_ndt_results(self):
        import pandas as pd
        from site_apps.central.src.services.excel_exporter import resolve_smb_inspection_item

        ndt_rows = [{"품명": "EXCITER 206/208", "Joint No.": "HELICAL GEAR"}]
        saved_records = pd.DataFrame([{"검사품명": "GEAR"}, {"검사품명": "PINION, SHAFT"}, {"검사품명": "GEAR"}])
        self.assertEqual(
            resolve_smb_inspection_item(saved_records, "EXCITER 206/208", ndt_rows),
            "GEAR, PINION, SHAFT",
        )
        self.assertEqual(
            resolve_smb_inspection_item(pd.DataFrame(), "GEAR", ndt_rows),
            "GEAR",
        )
        self.assertEqual(
            resolve_smb_inspection_item(pd.DataFrame([{"검사품명": ""}]), "", ndt_rows),
            "EXCITER 206/208",
        )

    def test_smb_daily_report_wraps_single_method_price_and_travel_remark_on_two_lines(self):
        import contextlib
        import datetime
        import io
        from openpyxl import load_workbook
        from site_apps.central.src.daily_work_report_manager import DailyWorkReportManager

        template = (
            Path(__file__).resolve().parents[1]
            / "src/site_apps/central/resources/Template_DailyWorkReport.xlsx"
        )
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp, "daily_smb.xlsx")
            data = {
                "date": datetime.date(2026, 12, 17),
                "company": "함감속기제작소",
                "company_is_contractor": True,
                "project_name": "함감속기제작소",
                "inspection_item": "GEAR",
                "c401_inspection_section": True,
                "methods": {
                    "MT(주간)": {
                        "method": "MT",
                        "shift": "주간",
                        "spec": "GEAR",
                        "unit": "EA",
                        "qty": 8,
                        "price": 33000,
                        "travel": 100000,
                        "total": 364000,
                    }
                },
            }
            with contextlib.redirect_stdout(io.StringIO()):
                DailyWorkReportManager(str(template)).generate_report(data, str(out_path))

            wb = load_workbook(out_path)
            try:
                ws = wb.active
                q15 = ws["Q15"]
                self.assertEqual(q15.value, "단가 33,000원/EA\n출장비 100,000원")
                self.assertTrue(q15.alignment.wrap_text)
                self.assertFalse(q15.alignment.shrink_to_fit)
                self.assertEqual(q15.font.size, 8.5)
            finally:
                wb.close()


if __name__ == "__main__":
    unittest.main()
