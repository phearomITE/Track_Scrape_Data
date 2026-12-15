import asyncio
import unittest
from types import SimpleNamespace
from unittest.mock import patch

from main import _scrape_missing_product_display, _validated_product_display_range


class ProductDisplayCliRangeTests(unittest.TestCase):
    def test_valid_august_range(self):
        self.assertEqual(
            _validated_product_display_range("2026-08-18", "2026-08-31"),
            ("2026-08-18", "2026-08-31"),
        )

    def test_reversed_range_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "cannot be after"):
            _validated_product_display_range("2026-09-18", "2026-08-31")

    def test_cross_month_range_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "inside one month"):
            _validated_product_display_range("2026-08-31", "2026-09-01")

    def test_missing_day_scrape_uses_only_requested_ranges(self):
        import banner_tracker.telegram_service as telegram_service

        calls = []

        class FakeTracker:
            def __init__(self, settings, db):
                self.settings = settings
                self.db = db

            async def start(self, **_kwargs):
                calls.append("start")

            async def disconnect(self):
                calls.append("disconnect")

            async def backfill_product_display(
                self, date_from, date_to, force=False, update_checkpoint=True,
            ):
                calls.append((date_from.date().isoformat(),
                              (date_to.date()).isoformat(), force, update_checkpoint))
                return {"messages": 10, "product_display_forms": 2,
                        "locations": 2, "errors": 0}

        settings = SimpleNamespace(
            timezone="Asia/Phnom_Penh", product_display_group_name="Display Product"
        )
        db = SimpleNamespace(product_display_groups=lambda: [dict(group_id=999)])
        with patch.object(telegram_service, "TelegramBannerTracker", FakeTracker):
            asyncio.run(_scrape_missing_product_display(
                settings, db, [("2026-08-28", "2026-08-31")]
            ))

        self.assertEqual(calls[0], "start")
        self.assertEqual(calls[1], ("2026-08-28", "2026-09-01", True, False))
        self.assertEqual(calls[-1], "disconnect")


if __name__ == "__main__":
    unittest.main()
