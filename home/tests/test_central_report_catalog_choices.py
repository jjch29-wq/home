from pathlib import Path
import sys
import unittest


sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.services.report_catalog_service import (
    report_item_names,
    save_report_catalog,
    search_catalog_items,
)


class ReportCatalogChoiceTests(unittest.TestCase):
    def test_item_names_match_company_legal_marker_variants(self):
        catalog = {
            "items": [
                {
                    "client": "주식회사 함감속기",
                    "method": "MT",
                    "item_name": "GEAR",
                    "from_report": True,
                },
                {
                    "client": "㈜함감속기",
                    "method": "MT",
                    "item_name": "SHAFT",
                    "from_report": True,
                },
                {
                    "client": "함감속기(주)",
                    "method": "PT",
                    "item_name": "PINION",
                    "from_report": True,
                },
                {
                    "client": "다른업체",
                    "method": "MT",
                    "item_name": "OTHER",
                    "from_report": True,
                },
            ]
        }

        self.assertEqual(report_item_names(catalog, "함감속기", "MT"), ["GEAR", "SHAFT"])

    def test_item_names_match_optional_manufacturer_suffix(self):
        catalog = {
            "items": [
                {
                    "client": "(주)함감속기제작소",
                    "method": "MT",
                    "item_name": "HELICAL GEAR",
                    "from_report": True,
                },
                {
                    "client": "제일감속기(주)",
                    "method": "MT",
                    "item_name": "OTHER GEAR",
                    "from_report": True,
                },
            ]
        }

        self.assertEqual(report_item_names(catalog, "함감속기", "MT"), ["HELICAL GEAR"])

    def test_item_names_still_require_matching_method_and_report_source(self):
        catalog = {
            "items": [
                {"client": "(주)함감속기", "method": "PT", "item_name": "PT ITEM", "from_report": True},
                {"client": "함감속기", "method": "MT", "item_name": "MANUAL", "from_report": False},
            ]
        }

        self.assertEqual(report_item_names(catalog, "함감속기", "MT"), [])

    def test_search_catalog_items_matches_ident_nos_and_manufacturer_alias(self):
        catalog = {
            "items": [
                {
                    "corp": "서울검사",
                    "client": "함감속기",
                    "customer": "금천씨스템㈜ / ㈜함감속기제작소",
                    "project_name": "GTX-A 입환 작업차",
                    "item_name": "KTS 290HP X 470RPM X 1/2.909",
                    "ident_nos": ["BEVEL PINION", "SPIRAL BEVEL GEAR"],
                    "method": "MT",
                    "standard": "KS",
                    "from_report": True,
                },
                {
                    "corp": "서울검사",
                    "client": "제일감속기(주)",
                    "item_name": "MODEL-X",
                    "ident_nos": ["BEVEL PINION"],
                    "method": "MT",
                    "standard": "KS",
                    "from_report": True,
                },
            ]
        }

        by_part = search_catalog_items(
            catalog, query="SPIRAL BEVEL GEAR", client_name="함감속기제작소", only_from_report=True,
        )
        self.assertEqual(len(by_part), 1)
        self.assertEqual(by_part[0]["client"], "함감속기")

    def test_catalog_dialog_renders_ident_nos_column(self):
        import tempfile
        import tkinter as tk
        from tkinter import ttk
        from unittest.mock import patch
        from site_apps.central.src import site_profile
        from site_apps.central.src.views.client_contract_tab import ClientContractTab

        with tempfile.TemporaryDirectory() as tmp:
            with patch.object(site_profile, "get_profiles_root", return_value=tmp):
                prof = site_profile.create_site_profile("cat_ui", "카탈로그UI", site_type="smb_general")
                save_report_catalog(
                    {
                        "clients": [{"name": "함감속기"}],
                        "items": [
                            {
                                "corp": "서울검사",
                                "client": "함감속기",
                                "customer": "㈜HVC / ㈜함감속기제작소",
                                "project_name": "",
                                "item_name": "EXCITER 206/208",
                                "ident_nos": ["HELICAL GEAR", "LONG SHAFT"],
                                "material": "SCM415",
                                "thickness": "N/A",
                                "method": "MT",
                                "standard": "KS",
                                "latest_report_no": "SIS/GI-HRM-MT-001",
                                "count": 2,
                                "from_report": True,
                            }
                        ],
                    },
                    prof,
                )
                root = tk.Tk()
                root.withdraw()
                try:
                    class DummyApp:
                        site_profile = prof
                        companies = []

                    tab = ClientContractTab(root, main_app=DummyApp())
                    tab._open_report_catalog_dialog()
                    win = [w for w in tab.winfo_children() if isinstance(w, tk.Toplevel)][0]
                    trees = []

                    def walk(widget):
                        if isinstance(widget, ttk.Treeview):
                            trees.append(widget)
                        for ch in widget.winfo_children():
                            walk(ch)

                    walk(win)
                    self.assertEqual(len(trees), 1)
                    tree = trees[0]
                    self.assertIn("ident", tree["columns"])
                    row_vals = tree.item(tree.get_children()[0], "values")
                    self.assertIn("HELICAL GEAR, LONG SHAFT", row_vals)
                    win.destroy()
                finally:
                    root.destroy()


if __name__ == "__main__":
    unittest.main()
