import tkinter as tk
from tkinter import ttk
import unittest

from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.reports.report_table_controller import ReportTableControllerMixin
from site_apps.central.src.reports.ndt_report_app import PMIReportApp


class PreviewHarness(ReportTableControllerMixin):
    def sort_by_column(self, *_args, **_kwargs):
        pass


class PMIPreviewElementTests(unittest.TestCase):
    def test_selected_element_replaces_fixed_preview_headings_and_row_key(self):
        root = create_root()
        root.withdraw()
        try:
            app = PreviewHarness()
            app.config = {}
            app.pmi_chem_elements = [
                tk.StringVar(root, value='Mn'),
                tk.StringVar(root, value='-'),
                tk.StringVar(root, value='-'),
                tk.StringVar(root, value='-'),
                tk.StringVar(root, value='-'),
            ]
            app.preview_tree = ttk.Treeview(
                root,
                columns=('ST', 'V', 'No', 'Date', 'Report No', 'Drawing No.',
                         'Joint No.', 'Location', 'Ni', 'Cr', 'Mo', 'Result'),
                show='headings',
            )
            app._sync_pmi_preview_element_columns()
            self.assertEqual(
                app.preview_tree['columns'],
                ('ST', 'V', 'No', 'Date', 'Report No', 'Drawing No.',
                 'Joint No.', 'Location', 'Mn', 'Result'),
            )
            self.assertEqual(app.preview_tree.heading('Mn', 'text'), 'Mn')
            self.assertEqual(app.column_keys[8:-1], ['Mn'])
        finally:
            root.destroy()

    def test_material_selection_replaces_primary_acceptance_criterion(self):
        root = create_root()
        root.withdraw()
        try:
            app = PMIReportApp.__new__(PMIReportApp)
            app.config = {}
            app.gapji_item = tk.StringVar(root, value='PIPE')
            app.gapji_material = tk.StringVar(root, value='A312-TP316L')
            app.pmi_chem_elements = [tk.StringVar(root, value='-') for _ in range(5)]
            app.pmi_chem_specs = [
                tk.StringVar(root, value='A312-TP304L: old criterion'),
                tk.StringVar(root, value='ER316L: retained weld criterion'),
                tk.StringVar(root, value=''),
            ]
            app.pmi_spec1_mat = tk.StringVar(root, value='A312-TP304L')
            app.pmi_spec2_mat = tk.StringVar(root, value='ER316L')
            app.pmi_spec3_mat = tk.StringVar(root, value='')
            app.save_settings = lambda: None
            app.log = lambda *_args, **_kwargs: None
            app._update_pmi_spec_labels = lambda: None

            app._on_pmi_material_changed()

            self.assertIn('A312-', app.pmi_chem_specs[0].get())
            self.assertIn('Ni:10.0 ~ 14.0%', app.pmi_chem_specs[0].get())
            self.assertIn('A312-TP316L', app.pmi_spec1_mat.get())
            self.assertEqual(app.pmi_chem_specs[1].get(), 'ER316L: retained weld criterion')
            self.assertEqual([v.get() for v in app.pmi_chem_elements[:3]], ['Ni', 'Cr', 'Mo'])
        finally:
            root.destroy()

    def test_sm355a_uses_legacy_central_xrf_acceptance_range(self):
        app = PMIReportApp.__new__(PMIReportApp)

        spec = app._lookup_pmi_material_spec('SM355A')

        self.assertEqual(spec['name'], 'SM355A')
        self.assertEqual(spec['elements'], ['Mn', '-', '-', '-', '-'])
        self.assertEqual(spec['limits'], {'Mn': (0.90, 1.50)})
        self.assertEqual(spec['specs'][0], 'SM355A: Mn:0.90 ~ 1.50%')


if __name__ == '__main__':
    unittest.main()
