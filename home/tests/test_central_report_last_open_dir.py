import os
import tempfile
import unittest
from unittest.mock import Mock, patch

from site_apps.central.src.reports.ndt_report_app import PMIReportApp
from site_apps.central.src.reports.report_table_controller import ReportTableControllerMixin


class Var:
    def __init__(self, value=""):
        self.value = value

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


class ReportLastOpenDirectoryTests(unittest.TestCase):
    def test_preview_json_directory_is_shared_and_persisted(self):
        with tempfile.TemporaryDirectory() as folder:
            controller = ReportTableControllerMixin()
            controller.config = {}
            controller.save_settings = Mock()
            selected = os.path.join(folder, "PMI_Data.json")

            remembered = controller._remember_dialog_path('PMI_PREVIEW_DATA_DIR', selected)

            self.assertEqual(remembered, folder)
            self.assertEqual(controller._remembered_dialog_dir('PMI_PREVIEW_DATA_DIR'), folder)
            controller.save_settings.assert_called_once_with(silent=True)

    def test_source_picker_reopens_and_persists_mode_directory(self):
        with tempfile.TemporaryDirectory() as remembered, tempfile.TemporaryDirectory() as selected:
            app = PMIReportApp.__new__(PMIReportApp)
            app.target_file_path = Var("")
            app.rt_target_file_path = Var("")
            app.kogas_target_file_path = Var("")
            app.pt_target_file_path = Var("")
            app.mt_target_file_path = Var("")
            app.paut_target_file_path = Var("")
            app.config = {"PMI_LAST_OPEN_DIR": remembered}
            app.save_settings = Mock()
            app._update_file_info = Mock()
            chosen = os.path.join(selected, "source.xlsx")

            with patch(
                "site_apps.central.src.reports.ndt_report_app.filedialog.askopenfilenames",
                return_value=(chosen,),
            ) as picker:
                app._browse_file(app.target_file_path, [("Excel", "*.xlsx")])

            self.assertEqual(picker.call_args.kwargs["initialdir"], remembered)
            self.assertEqual(app.config["PMI_LAST_OPEN_DIR"], selected)
            self.assertEqual(app.target_file_path.get(), chosen)
            app.save_settings.assert_called_once_with(silent=True)


if __name__ == "__main__":
    unittest.main()
