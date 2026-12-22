import unittest
from pathlib import Path

from warehouse.etl.historical_excel import BRAND_COLUMNS, read_clean_banner_history


class CleanAugustHistoryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.path = (
            Path(__file__).resolve().parents[1]
            / "reference" / "All Banner Tracking-01 to 31-Aug-2026.xlsx"
        )
        cls.forms, cls.details = read_clean_banner_history(cls.path)

    def test_clean_workbook_is_loaded_as_august_history(self):
        self.assertEqual(len(self.forms), 2735)
        self.assertEqual(sum(row["quantity"] for row in self.details), 3673)
        self.assertTrue(all(row["submitted_at"].startswith("2026-08-") for row in self.forms))

    def test_authoritative_quantities_and_message_ids_are_retained(self):
        self.assertEqual(set(BRAND_COLUMNS), {row["banner_name"] for row in self.details})
        self.assertEqual(len({(row["group_id"], row["message_id"]) for row in self.forms}), len(self.forms))
        self.assertTrue(all(isinstance(row["message_id"], int) for row in self.forms))

    def test_clean_source_is_auditable(self):
        self.assertTrue(all(row["source_file"] == self.path.name for row in self.forms))
        self.assertTrue(all(row["source_row"] >= 3 for row in self.forms))


if __name__ == "__main__":
    unittest.main()
