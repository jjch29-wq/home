import unittest

from site_apps.central.src.reports.report_table_controller import ReportTableControllerMixin


class Var:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value


class Tree:
    def __init__(self):
        self.options = {}
        self.headings = {}
        self.columns = {}

    def __setitem__(self, key, value):
        self.options[key] = value

    def heading(self, column, **options):
        self.headings[column] = options

    def column(self, column, **options):
        self.columns[column] = options


class Harness(ReportTableControllerMixin):
    def sort_by_column(self, *_args, **_kwargs):
        pass


class PMIElementColumnSyncTests(unittest.TestCase):
    def test_preview_columns_follow_unique_configured_elements(self):
        app = Harness()
        app.preview_tree = Tree()
        app.pmi_chem_elements = [Var('Mn'), Var('-'), Var('Mn'), Var('Cr'), Var('')]

        app._sync_pmi_preview_element_columns()

        self.assertEqual(
            app.preview_tree.options['columns'],
            ('ST', 'V', 'No', 'Date', 'Report No', 'Drawing No.', 'Joint No.', 'Location', 'Mn', 'Cr', 'Result'),
        )
        self.assertEqual(app.column_keys[8:-1], ['Mn', 'Cr'])
        self.assertEqual(app.preview_tree.headings['Mn']['text'], 'Mn')


if __name__ == '__main__':
    unittest.main()
