import unittest

from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.reports.report_extraction_mixin import ReportExtractionMixin
from site_apps.central.src.reports.report_table_controller import ReportTableControllerMixin


class Var:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


class Harness(ReportExtractionMixin, ReportTableControllerMixin):
    def to_float(self, value):
        try:
            return float(value)
        except (TypeError, ValueError):
            return 0.0

    def _get_val_ci(self, item, key):
        return next((value for name, value in item.items() if name.lower() == key.lower()), None)

    def populate_preview(self, *_args, **_kwargs):
        pass

    def log(self, *_args, **_kwargs):
        pass


class PMIComplianceLabelTests(unittest.TestCase):
    def test_match_and_low_element_labels_preserve_instrument_result(self):
        app = Harness()
        app.element_filters = [{'key': Var('Mn'), 'min': Var('0.90'), 'max': Var('1.50')}]
        app.extracted_data = [
            {'Mn': 1.05, 'Result': 'ALL MATCH'},
            {'Mn': 0.35, 'Result': 'General Metals'},
        ]

        app.evaluate_pmi_data_compliance(show_msg=False)

        self.assertEqual(app.extracted_data[0]['Grade'], 'MATCH')
        self.assertEqual(app.extracted_data[1]['Grade'], 'NG (LOW Mn)')
        self.assertEqual(app.extracted_data[0]['InstrumentResult'], 'ALL MATCH')
        self.assertEqual(app.extracted_data[1]['InstrumentResult'], 'General Metals')

    def test_pmi_preview_state_round_trip_restores_elements_and_specs(self):
        app = Harness()
        app.pmi_chem_elements = [Var('Mn'), Var('-'), Var('-'), Var('-'), Var('-')]
        app.pmi_chem_specs = [Var('0.90~1.50'), Var(''), Var('')]
        app.pmi_spec1_mat = Var('SM355A')
        app.pmi_spec2_mat = Var('')
        app.pmi_spec3_mat = Var('')
        app.gapji_material = Var('SM355A')
        app.gapji_project = Var('25-F-K지역 시설공사')

        saved = app._collect_pmi_preview_state()

        restored = Harness()
        restored.pmi_chem_elements = [Var('Ni'), Var('Cr'), Var('Mo'), Var('-'), Var('-')]
        restored.pmi_chem_specs = [Var(''), Var(''), Var('')]
        restored.pmi_spec1_mat = Var('')
        restored.pmi_spec2_mat = Var('')
        restored.pmi_spec3_mat = Var('')
        restored.gapji_material = Var('')
        restored.gapji_project = Var('')

        restored._apply_pmi_preview_state(saved)

        self.assertEqual([v.get() for v in restored.pmi_chem_elements], ['Mn', '-', '-', '-', '-'])
        self.assertEqual([v.get() for v in restored.pmi_chem_specs], ['0.90~1.50', '', ''])
        self.assertEqual(restored.pmi_spec1_mat.get(), 'SM355A')
        self.assertEqual(restored.gapji_material.get(), 'SM355A')
        self.assertEqual(restored.gapji_project.get(), '25-F-K지역 시설공사')

    def test_sync_pmi_preview_element_columns_switches_without_tcl_error(self):
        import tkinter as tk
        from tkinter import ttk

        root = create_root()
        root.withdraw()
        try:
            app = Harness()
            app.preview_tree = ttk.Treeview(
                root,
                columns=('ST', 'V', 'No', 'Date', 'Report No', 'Drawing No.', 'Joint No.', 'Location', 'Ni', 'Cr', 'Mo', 'Result'),
                show='headings',
            )
            app.preview_tree['displaycolumns'] = app.preview_tree['columns']
            app.pmi_chem_elements = [Var('Mn'), Var('-'), Var('-'), Var('-'), Var('-')]

            app._sync_pmi_preview_element_columns()

            self.assertEqual(
                tuple(app.preview_tree['columns']),
                ('ST', 'V', 'No', 'Date', 'Report No', 'Drawing No.', 'Joint No.', 'Location', 'Mn', 'Result'),
            )
            self.assertEqual(
                tuple(app.preview_tree['displaycolumns']),
                ('ST', 'V', 'No', 'Date', 'Report No', 'Drawing No.', 'Joint No.', 'Location', 'Mn', 'Result'),
            )
            self.assertIn('Mn', app.column_keys)
            self.assertNotIn('Ni', app.column_keys)
        finally:
            root.destroy()

    def test_preview_data_dir_is_remembered_and_reused(self):
        import os
        import tempfile

        with tempfile.TemporaryDirectory() as tmpdir:
            app = Harness()
            app.config = {}
            saved_calls = []
            app.save_settings = lambda silent=False: saved_calls.append(silent)

            sample_file = os.path.join(tmpdir, "PMI_Data.json")
            app._remember_preview_data_dir("PMI", sample_file)

            self.assertEqual(app.config["PMI_PREVIEW_DATA_DIR"], tmpdir)
            self.assertEqual(app._get_preview_data_initial_dir("PMI"), tmpdir)
            self.assertEqual(saved_calls, [True])

    def test_extract_only_blocks_reentrant_calls_and_releases_lock(self):
        app = Harness()
        app.save_settings = lambda: None
        app.target_file_path = Var("dummy.xls")
        calls = []

        def fake_extract(mode, path, show_msg=True):
            calls.append((mode, path, show_msg))
            # Simulate a second click arriving while extraction is still running
            nested = app.extract_only(show_msg=True)
            self.assertFalse(nested)
            return True

        app._extract_single_file = fake_extract

        self.assertTrue(app.extract_only(show_msg=True))
        self.assertEqual(len(calls), 1)
        self.assertFalse(app._extracting_data)


if __name__ == '__main__':
    unittest.main()
