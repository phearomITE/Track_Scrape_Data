import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from banner_tracker.database import Database


class AllExportOneDayOverlapTests(unittest.TestCase):
    def test_each_export_refreshes_previous_day_before_new_day(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Database(Path(directory) / "tracking.db")
            db.upsert_group(101, "R1-CA1", "R1", "CA1", "EXECUTION")
            db.upsert_group(202, "Display Product", "PD", "DISPLAY", "PRODUCT_DISPLAY")
            zone = ZoneInfo("Asia/Phnom_Penh")
            for track, group_id, start in (
                ("BANNER", 101, "2026-08-19"),
                ("OUTLET_VISIT", 101, "2026-08-18"),
                ("PRODUCT_DISPLAY", 101, "2026-08-01"),
            ):
                db.mark_track_range_complete(
                    track,
                    group_id,
                    datetime.fromisoformat(start).replace(tzinfo=zone),
                    datetime.fromisoformat("2026-08-27").replace(tzinfo=zone),
                )
                self.assertEqual(
                    db.missing_track_ranges_with_overlap(
                        track, start, "2026-08-27", force=False,
                    ),
                    [("2026-08-26", "2026-08-27")],
                )

    def test_completed_selected_day_is_still_refreshed_for_late_reports(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Database(Path(directory) / "tracking.db")
            db.upsert_group(101, "R5-PUK7", "R5", "PUK7", "EXECUTION")
            zone = ZoneInfo("Asia/Phnom_Penh")
            db.mark_track_range_complete(
                "BANNER",
                101,
                datetime(2026, 8, 19, tzinfo=zone),
                datetime(2026, 8, 29, tzinfo=zone),
            )
            self.assertEqual(
                db.missing_track_ranges_with_overlap(
                    "BANNER", "2026-08-19", "2026-08-28", force=False,
                ),
                [("2026-08-27", "2026-08-28")],
            )


if __name__ == "__main__":
    unittest.main()
