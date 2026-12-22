import unittest

from site_apps.central.src.views.app_dialogs import _list_selection_value


class ListSelectionValueTests(unittest.TestCase):
    def test_multiple_inspection_items_are_combined_without_duplicates(self):
        self.assertEqual(
            _list_selection_value(['BRACKET', 'COLUMN', 'BRACKET'], multiple=True),
            'BRACKET, COLUMN',
        )

    def test_single_selection_keeps_first_item(self):
        self.assertEqual(_list_selection_value(['BRACKET', 'COLUMN']), 'BRACKET')


if __name__ == '__main__':
    unittest.main()
