import tempfile
import unittest
from pathlib import Path

from banner_tracker.settings import Settings


class MonthlyBannerTemplateTests(unittest.TestCase):
    def test_september_template_is_selected_when_installed(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            fallback = root / "All Banner Tracking in Aug'26.xlsx"
            september = root / "All Banner Tracking in Sep'26.xlsx"
            fallback.touch()
            september.touch()
            settings = Settings(
                api_id=0, api_hash="", phone="", session_path=root / "session",
                timezone="Asia/Phnom_Penh", expected_groups=65,
                group_keyword="Execution Excellent",
                product_display_group_name="Display Product",
                banner_mapping_group_name="Banner Mapping", gps_window_minutes=10,
                database_path=root / "db.sqlite", template_path=fallback,
                report_gp_template_path=root / "gp.xlsx",
                staff_master_path=root / "staff.xlsx", export_dir=root / "exports",
                aliases_path=root / "aliases.json", invalid_report_alert_mode="off",
                scrape_concurrency=2, telegram_connect_timeout=15,
                telegram_connection_retries=3, telegram_request_retries=3,
                telegram_retry_delay=3,
            )
            self.assertEqual(settings.banner_template_for_month("2026-09"), september)
            self.assertEqual(settings.banner_template_for_month("2026-10"), fallback)


if __name__ == "__main__":
    unittest.main()
