import unittest
from datetime import date

from banner_tracker.reporting_period import (
    month_end,
    month_start,
    monthly_filename,
    monthly_filenames,
    resolve_monthly_export_range,
    resolve_reporting_range,
)


class ReportingPeriodTests(unittest.TestCase):
    def test_current_month_uses_month_to_date(self):
        self.assertEqual(
            resolve_reporting_range("2026-09", today=date(2026, 9, 1)),
            ("2026-09-01", "2026-09-01"),
        )
        self.assertEqual(
            resolve_reporting_range("2026-09", today=date(2026, 9, 17)),
            ("2026-09-01", "2026-09-17"),
        )

    def test_past_month_uses_full_calendar_month(self):
        self.assertEqual(month_start("2026-08"), date(2026, 8, 1))
        self.assertEqual(month_end("2026-08"), date(2026, 8, 31))
        self.assertEqual(
            resolve_reporting_range("2026-08", today=date(2026, 9, 1)),
            ("2026-08-01", "2026-08-31"),
        )

    def test_earliest_cutoff_applies_only_when_needed(self):
        self.assertEqual(
            resolve_reporting_range(
                "2026-08", earliest="2026-08-18", today=date(2026, 9, 1)
            ),
            ("2026-08-18", "2026-08-31"),
        )
        self.assertEqual(
            resolve_reporting_range(
                "2026-09", earliest="2026-08-18", today=date(2026, 9, 1)
            ),
            ("2026-09-01", "2026-09-01"),
        )

    def test_future_or_cross_month_selection_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "future"):
            resolve_reporting_range("2026-10", today=date(2026, 9, 1))
        with self.assertRaisesRegex(ValueError, "inside REPORT_MONTH"):
            resolve_reporting_range(
                "2026-09", "range", date_from="2026-09-01", date_to="2026-10-01"
            )

    def test_monthly_filenames_change_automatically(self):
        self.assertEqual(
            monthly_filename("outlet_visit", "2026-09"),
            "Outlet Visit in Sep'26.xlsx",
        )

    def test_single_day_scrape_exports_month_to_selected_day(self):
        scrape_from, scrape_to = resolve_reporting_range(
            "2026-09", "single_day", selected_day="2026-09-17"
        )
        self.assertEqual((scrape_from, scrape_to), ("2026-09-17", "2026-09-17"))
        self.assertEqual(
            resolve_monthly_export_range("2026-09", scrape_to),
            ("2026-09-01", "2026-09-17"),
        )
        self.assertEqual(
            list(monthly_filenames("2026-09").values()),
            [
                "All Banner Tracking in Sep'26.xlsx",
                "Outlet Visit in Sep'26.xlsx",
                "Product Display in Sep'26.xlsx",
                "Combined Tracking Summary in Sep'26.xlsx",
                "Report GP in Sep'26.xlsx",
                "CMFB Calendar 2027 Tracking in Sep'26.xlsx",
            ],
        )


if __name__ == "__main__":
    unittest.main()
