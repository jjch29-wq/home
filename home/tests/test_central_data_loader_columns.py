import unittest

import pandas as pd

from site_apps.central.src.services.data_loader import normalize_and_coalesce_columns


class NormalizeAndCoalesceColumnsTests(unittest.TestCase):
    def test_whitespace_variants_are_merged_without_losing_values(self):
        source = pd.DataFrame(
            [["first", None, 1], ["", "fallback", 2]],
            columns=["검사 방법", "검사방법", "Usage"],
        )

        result = normalize_and_coalesce_columns(source)

        self.assertTrue(result.columns.is_unique)
        self.assertEqual(result.columns.tolist(), ["검사방법", "Usage"])
        self.assertEqual(result["검사방법"].tolist(), ["first", "fallback"])
        self.assertEqual(result["Usage"].tolist(), [1, 2])

    def test_unique_columns_keep_their_values(self):
        source = pd.DataFrame({" Site ": ["A"], "Usage": [3]})

        result = normalize_and_coalesce_columns(source)

        self.assertEqual(result.columns.tolist(), ["Site", "Usage"])
        self.assertEqual(result.iloc[0].to_dict(), {"Site": "A", "Usage": 3})

    def test_empty_frame_also_gets_unique_columns(self):
        source = pd.DataFrame(columns=["검사 방법", "검사방법"])

        result = normalize_and_coalesce_columns(source)

        self.assertEqual(result.columns.tolist(), ["검사방법"])
        self.assertTrue(result.columns.is_unique)

    def test_normalized_frame_can_accept_a_new_record(self):
        source = pd.DataFrame(
            [["RT", None]],
            columns=["검사 방법", "검사방법"],
        )

        normalized = normalize_and_coalesce_columns(source)
        combined = pd.concat(
            [normalized, pd.DataFrame([{"검사방법": "PAUT"}])],
            ignore_index=True,
        )

        self.assertEqual(combined["검사방법"].tolist(), ["RT", "PAUT"])


if __name__ == "__main__":
    unittest.main()
