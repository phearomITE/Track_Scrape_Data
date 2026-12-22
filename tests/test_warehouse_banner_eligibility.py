import sqlite3
import unittest

from warehouse.etl.banner_eligibility import has_meaningful_banner_text
from warehouse.etl.run import source_rows


class WarehouseBannerEligibilityTests(unittest.TestCase):
    def test_bare_categories_are_not_reportable(self):
        for value in ("water", "Water", "Soft Drink", "Beer"):
            with self.subTest(value=value):
                self.assertFalse(has_meaningful_banner_text(value))

    def test_categories_with_reported_values_are_reportable(self):
        for value in ("Water 1", "Soft Drink: 2", "Beer:1 / Water:0"):
            with self.subTest(value=value):
                self.assertTrue(has_meaningful_banner_text(value))

    def test_bronze_payload_gets_excel_eligibility_flag(self):
        connection = sqlite3.connect(":memory:")
        connection.row_factory = sqlite3.Row
        connection.execute(
            """CREATE TABLE banner_forms(
                group_id INTEGER, message_id INTEGER, submitted_at TEXT,
                original_banner_text TEXT
            )"""
        )
        connection.executemany(
            "INSERT INTO banner_forms VALUES(?,?,?,?)",
            [
                (1, 1, "2026-09-04T08:35:08+07:00", "water"),
                (1, 2, "2026-09-04T08:36:08+07:00", "Water 1"),
            ],
        )
        rows = list(source_rows(connection, "banner_forms"))
        self.assertFalse(rows[0]["is_reportable_banner"])
        self.assertTrue(rows[1]["is_reportable_banner"])

