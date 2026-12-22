import asyncio
import sqlite3
import sys
import tempfile
import types
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch


try:
    import telethon  # noqa: F401
except ModuleNotFoundError:
    telethon_module = types.ModuleType("telethon")
    telethon_module.TelegramClient = object
    telethon_module.events = SimpleNamespace(NewMessage=object)
    errors_module = types.ModuleType("telethon.errors")
    errors_module.FloodWaitError = type("FloodWaitError", (Exception,), {})
    connection_module = types.ModuleType("telethon.network.connection")
    connection_module.ConnectionTcpAbridged = object
    tcpabridged_module = types.ModuleType("telethon.network.connection.tcpabridged")
    tcpabridged_module.ConnectionTcpAbridged = object
    sys.modules["telethon"] = telethon_module
    sys.modules["telethon.errors"] = errors_module
    sys.modules["telethon.network"] = types.ModuleType("telethon.network")
    sys.modules["telethon.network.connection"] = connection_module
    sys.modules["telethon.network.connection.tcpabridged"] = tcpabridged_module

from banner_tracker.report_bundle import (  # noqa: E402
    BANNER_FILENAME,
    OUTLET_VISIT_FILENAME,
    PRODUCT_DISPLAY_FILENAME,
    COMBINED_SUMMARY_FILENAME,
    REPORT_GP_FILENAME,
    export_four_reports,
    export_three_reports,
)
from banner_tracker.telegram_service import TelegramBannerTracker  # noqa: E402


class FakeDatabase:
    def __init__(self):
        self.calls = []

    def rebuild_banner_details(self, _normalizer, start, end):
        self.calls.append(("banner", start, end))

    def recover_forms_from_saved_sources(self, _normalizer, start, end):
        self.calls.append(("recover", start, end))
        return {"forms_recovered": 0}

    def rebuild_product_display(self, start, end):
        self.calls.append(("product", start, end))

    def rebuild_gps_links(self, start, end, same_sender_window_minutes):
        self.calls.append(("gps", start, end, same_sender_window_minutes))

    def rebuild_outlet_visits(self, start, end):
        self.calls.append(("outlet", start, end))


class Session:
    def close(self):
        return None


class LockClient:
    def __init__(self, failures=0):
        self.failures = failures
        self.connected = False
        self.session = Session()

    async def connect(self):
        if self.failures:
            self.failures -= 1
            raise sqlite3.OperationalError("database is locked")
        self.connected = True

    async def disconnect(self):
        self.connected = False

    def is_connected(self):
        return self.connected


class ThreeExportsAndSessionLockTests(unittest.IsolatedAsyncioTestCase):
    def test_four_exports_use_stable_names(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            settings = SimpleNamespace(
                export_dir=root / "exports",
                aliases_path=root / "aliases.json",
                template_path=root / "template.xlsx",
            )
            settings.aliases_path.write_text("{}", encoding="utf-8")
            database = FakeDatabase()
            export_calls = []

            def save(output):
                output.parent.mkdir(parents=True, exist_ok=True)
                output.write_bytes(b"test")
                return output

            def write_banner(_db, _template, output, _start, _end):
                export_calls.append(("banner", _start, _end))
                return save(output)

            def write_outlet(_db, output, _start, _end):
                export_calls.append(("outlet", _start, _end))
                return save(output)

            def write_outlet_with_staff(_db, output, _start, _end, _staff):
                return write_outlet(_db, output, _start, _end)

            def write_product(_db, _template, output, _start, _end, _staff):
                export_calls.append(("product", _start, _end))
                return save(output)

            def write_combined(_db, output, _start, _end, **kwargs):
                export_calls.append(("combined", _start, _end, kwargs))
                return save(output)

            def write_report_gp(_db, output, _start, _end, _template, _staff):
                export_calls.append(("report_gp", _start, _end))
                return save(output)

            with (
                patch("banner_tracker.report_bundle.export_excel", side_effect=write_banner),
                patch("banner_tracker.report_bundle.export_outlet_visit", side_effect=write_outlet_with_staff),
                patch("banner_tracker.report_bundle.export_product_display", side_effect=write_product),
                patch("banner_tracker.report_bundle.export_combined_summary", side_effect=write_combined),
                patch("banner_tracker.report_bundle.export_report_gp", side_effect=write_report_gp),
            ):
                outputs = export_four_reports(database, settings, "2026-08-01", "2026-08-20")

            self.assertEqual(
                [path.name for path in outputs.values()],
                [BANNER_FILENAME, OUTLET_VISIT_FILENAME, PRODUCT_DISPLAY_FILENAME, COMBINED_SUMMARY_FILENAME, REPORT_GP_FILENAME],
            )
            self.assertEqual(len(list(settings.export_dir.glob("*.xlsx"))), 5)
            self.assertEqual(database.calls, [
                ("recover", "2026-08-19", "2026-08-20"),
                ("outlet", "2026-08-18", "2026-08-20"),
                ("banner", "2026-08-19", "2026-08-20"),
                ("product", "2026-08-01", "2026-08-20"),
                ("gps", "2026-08-19", "2026-08-20", 60),
            ])
            self.assertEqual(export_calls[:3], [
                ("banner", "2026-08-01", "2026-08-20"),
                ("outlet", "2026-08-18", "2026-08-20"),
                ("product", "2026-08-01", "2026-08-20"),
            ])
            self.assertEqual(export_calls[3], ("report_gp", "2026-08-18", "2026-08-20"))
            kind, combined_start, combined_end, combined_kwargs = export_calls[4]
            self.assertEqual((kind, combined_start, combined_end), (
                "combined", "2026-08-01", "2026-08-20",
            ))
            self.assertEqual(combined_kwargs, {
                "banner_start_date": "2026-08-01",
                "outlet_start_date": "2026-08-18",
                "product_start_date": "2026-08-01",
                "banner_workbook": outputs["Banner"],
                "outlet_workbook": outputs["Outlet Visit"],
                "product_workbook": outputs["Product Display"],
            })

    def test_old_export_three_name_now_returns_complete_four_file_bundle(self):
        self.assertIsNotNone(export_three_reports)

    def test_september_bundle_uses_september_names_and_windows(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            settings = SimpleNamespace(
                export_dir=root / "exports",
                aliases_path=root / "aliases.json",
                template_path=root / "template.xlsx",
            )
            settings.aliases_path.write_text("{}", encoding="utf-8")
            database = FakeDatabase()
            calls = []

            def save(label, output, start, end, **kwargs):
                calls.append((label, start, end, kwargs))
                output.parent.mkdir(parents=True, exist_ok=True)
                output.write_bytes(b"test")
                return output

            with (
                patch(
                    "banner_tracker.report_bundle.export_excel",
                    side_effect=lambda _db, _template, output, start, end:
                        save("banner", output, start, end),
                ),
                patch(
                    "banner_tracker.report_bundle.export_outlet_visit",
                    side_effect=lambda _db, output, start, end, _staff:
                        save("outlet", output, start, end),
                ),
                patch(
                    "banner_tracker.report_bundle.export_product_display",
                    side_effect=lambda _db, _template, output, start, end, _staff:
                        save("product", output, start, end),
                ),
                patch(
                    "banner_tracker.report_bundle.export_report_gp",
                    side_effect=lambda _db, output, start, end, _template, _staff:
                        save("report_gp", output, start, end),
                ),
                patch(
                    "banner_tracker.report_bundle.export_combined_summary",
                    side_effect=lambda _db, output, start, end, **kwargs:
                        save("combined", output, start, end, **kwargs),
                ),
            ):
                # Simulates DATE_MODE='single_day' for 17-Sep. The scrape can
                # stay daily while every stable workbook remains cumulative.
                outputs = export_four_reports(
                    database, settings, "2026-09-17", "2026-09-17"
                )

            self.assertEqual(
                [path.name for path in outputs.values()],
                [
                    "All Banner Tracking in Sep'26.xlsx",
                    "Outlet Visit in Sep'26.xlsx",
                    "Product Display in Sep'26.xlsx",
                    "Combined Tracking Summary in Sep'26.xlsx",
                    "Report GP in Sep'26.xlsx",
                ],
            )
            self.assertEqual(
                database.calls,
                [
                    ("recover", "2026-09-01", "2026-09-17"),
                    ("outlet", "2026-09-01", "2026-09-17"),
                    ("banner", "2026-09-01", "2026-09-17"),
                    ("product", "2026-09-01", "2026-09-17"),
                    ("gps", "2026-09-01", "2026-09-17", 60),
                ],
            )
            self.assertTrue(all(start == "2026-09-01" for _, start, _end, _ in calls))
            self.assertTrue(all(end == "2026-09-17" for _, _start, end, _ in calls))

    async def test_short_session_lock_retries_with_fresh_client(self):
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        tracker.settings = SimpleNamespace(
            telegram_connection_retries=3,
            telegram_retry_delay=0,
            session_path=Path("data/banner_tracker"),
        )
        tracker.client = LockClient(failures=1)
        replacement = LockClient()
        tracker._build_client = lambda: replacement

        await tracker._connect_with_session_lock_retry(timeout=1)
        self.assertTrue(replacement.is_connected())

    async def test_persistent_session_lock_has_actionable_error(self):
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        tracker.settings = SimpleNamespace(
            telegram_connection_retries=1,
            telegram_retry_delay=0,
            session_path=Path("data/banner_tracker"),
        )
        tracker.client = LockClient(failures=10)
        tracker._build_client = lambda: LockClient(failures=10)

        with self.assertRaisesRegex(RuntimeError, "another Jupyter kernel|Another Jupyter kernel"):
            await tracker._connect_with_session_lock_retry(timeout=1)

    async def test_temporary_telegram_value_error_rebuilds_client(self):
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        tracker.settings = SimpleNamespace(
            telegram_connection_retries=3,
            telegram_retry_delay=0,
            session_path=Path("data/banner_tracker"),
        )

        class TemporaryFailureClient(LockClient):
            async def connect(self):
                raise ValueError("Request was unsuccessful 4 time(s)")

        tracker.client = TemporaryFailureClient()
        replacement = LockClient()
        tracker._build_client = lambda: replacement

        await tracker._connect_with_session_lock_retry(timeout=1)
        self.assertTrue(replacement.is_connected())

    async def test_unrelated_value_error_is_not_retried(self):
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        tracker.settings = SimpleNamespace(
            telegram_connection_retries=3,
            telegram_retry_delay=0,
            session_path=Path("data/banner_tracker"),
        )

        class BadClient(LockClient):
            async def connect(self):
                raise ValueError("bad configuration")

        tracker.client = BadClient()
        tracker._build_client = lambda: LockClient()

        with self.assertRaisesRegex(ValueError, "bad configuration"):
            await tracker._connect_with_session_lock_retry(timeout=1)


if __name__ == "__main__":
    unittest.main()
