import asyncio
import sqlite3
import sys
import tempfile
import types
import unittest
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook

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

from banner_tracker.database import Database
from banner_tracker.parser import BannerNormalizer, ParsedForm
from banner_tracker.product_display_exporter import export_product_display
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker


PRODUCT_REPORT = """Dealer: KRG7
Outlet Name: Test Outlet
Phone: 0969166909
Outlet Type: WS
Banner Type: Water 1m
PROGRAM:
POSM:
Emergency Outlet:
Attacking Stock:
Tour Program: 1
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
*Product Display : Yes
*Remark Issues:"""


class ProductDisplayGroupIsolationTests(unittest.TestCase):
    def test_existing_database_migrates_without_resetting_execution_groups(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "old.db"
            con = sqlite3.connect(path)
            con.execute(
                """CREATE TABLE telegram_groups(
                       group_id INTEGER PRIMARY KEY, group_name TEXT NOT NULL,
                       region TEXT NOT NULL, dealer TEXT NOT NULL,
                       is_active INTEGER NOT NULL DEFAULT 1,
                       discovered_at TEXT NOT NULL
                   )"""
            )
            con.execute(
                "INSERT INTO telegram_groups VALUES(101,'R1-CA1 Execution Excellent','R1','CA1',1,'old')"
            )
            con.commit()
            con.close()

            db = Database(path)
            row = db.groups()[0]
            self.assertEqual(row["dealer"], "CA1")
            self.assertEqual(row["source_kind"], "EXECUTION")

    def test_group_catalog_keeps_execution_and_product_sources_separate(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / "tracking.db")
            db.upsert_group(101, "R1-CA1 Execution Excellent", "R1", "CA1")
            db.upsert_group(
                999, "Display Product", "PD", "DISPLAY",
                source_kind="PRODUCT_DISPLAY",
            )

            self.assertEqual(len(db.groups()), 1)
            self.assertEqual(db.product_display_groups()[0]["group_id"], 101)

            db.begin_group_discovery("EXECUTION")
            self.assertEqual(len(db.groups()), 0)
            self.assertEqual(len(db.product_display_groups()), 0)

    def test_central_message_uses_body_dealer_and_writes_no_banner_or_outlet(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "tracking.db")
            db.upsert_group(
                999, "Display Product", "PD", "DISPLAY",
                source_kind="PRODUCT_DISPLAY",
            )
            base_settings = Settings.load(require_telegram=False)
            settings = replace(
                base_settings,
                database_path=root / "tracking.db",
                session_path=root / "telegram_session",
            )
            # Build only the pure message-processing portion. Other regression
            # tests intentionally stub Telethon when it is unavailable in CI.
            tracker = object.__new__(TelegramBannerTracker)
            tracker.settings = settings
            tracker.db = db
            tracker.normalizer = BannerNormalizer(settings.aliases_path)
            tracker._sender_cache = {}
            sender = SimpleNamespace(
                id=55, first_name="Original", last_name="Sender",
                title="", username="original_sender",
            )
            message = SimpleNamespace(
                id=700, date=datetime(2026, 8, 21, 2, tzinfo=ZoneInfo("UTC")),
                geo=None, raw_text=PRODUCT_REPORT, sender_id=55, sender=sender,
                fwd_from=SimpleNamespace(from_id=None, from_name="Visal Original"),
                post_author="", reply_to=None,
            )

            status = asyncio.run(tracker.process_product_display_message(
                message, dict(group_id=999, source_kind="PRODUCT_DISPLAY")
            ))
            self.assertEqual(status, "PRODUCT_DISPLAY_SAVED")

            with db.connect() as con:
                row = con.execute(
                    "SELECT * FROM banner_forms WHERE group_id=999 AND message_id=700"
                ).fetchone()
                self.assertEqual(row["dealer"], "KRG7")
                self.assertEqual(row["region"], "R5")
                self.assertEqual(row["product_display"], "Yes")
                self.assertEqual(row["original_banner_text"], "")
                self.assertEqual(row["sender_name"], "Visal Original")
                self.assertLess(int(row["sender_id"]), 0)
                self.assertEqual(
                    con.execute("SELECT COUNT(*) FROM banner_details").fetchone()[0], 0
                )

            db.rebuild_outlet_visits("2026-08-01", "2026-08-31")
            with db.connect() as con:
                self.assertEqual(
                    con.execute("SELECT COUNT(*) FROM outlet_visits").fetchone()[0], 0
                )

    def test_product_export_uses_execution_groups_and_removes_region_totals(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "tracking.db")
            db.upsert_group(101, "R1-CA1 Execution Excellent", "R1", "CA1")
            db.upsert_group(
                999, "Display Product", "PD", "DISPLAY",
                source_kind="PRODUCT_DISPLAY",
            )
            sent = datetime(2026, 8, 21, 9, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            for group_id, dealer, region, outlet in (
                (101, "CA1", "R1", "Must Be Exported"),
                (999, "KRG7", "R5", "Must Be Ignored"),
            ):
                db.save_form(
                    group_id=group_id, message_id=group_id, submitted_at=sent,
                    sender_id=1, sender_name="Tester", sender_username="tester",
                    region=region, dealer=dealer,
                    form=ParsedForm(
                        dealer=dealer, outlet_name=outlet, phone="012345678",
                        outlet_type="WS", banner_text="", product_display="Yes",
                    ),
                    items=[], raw_text=(
                        f"Dealer: {dealer}\nOutlet Name: {outlet}\nBanner Type:\n"
                        "*Product Display: Yes"
                    ),
                )

            with db.connect() as con:
                con.execute(
                    """UPDATE banner_forms SET latitude=11.5564,longitude=104.9282
                       WHERE group_id=101 AND message_id=101"""
                )

            staff_master = root / "staff.xlsx"
            staff_workbook = Workbook()
            staff_sheet = staff_workbook.active
            staff_sheet.title = "List_Name_ID"
            staff_sheet.append(["ID", "Name", "Position", "Telegram ID"])
            staff_sheet.append(["EMP001", "Mapped Tester", "Sales Officer", 1])
            staff_workbook.save(staff_master)

            output = root / "Product Display.xlsx"
            with patch.object(db, "rebuild_product_display_gps_links", return_value={}):
                export_product_display(
                    db, root / "unused.xlsx", output, "2026-08-01", "2026-08-31",
                    staff_master,
                )
            workbook = load_workbook(output, data_only=False)
            detail = workbook["Detail"]
            exported_outlets = [
                detail.cell(row, 4).value for row in range(2, detail.max_row + 1)
                if detail.cell(row, 4).value
            ]
            self.assertEqual(exported_outlets, ["Must Be Exported"])
            self.assertEqual(detail["F2"].value, 1)
            self.assertEqual(detail.auto_filter.ref, "A1:R2")

            for sheet_name in ("Detail", "Summary", "Performance"):
                labels = {str(row[0].value or "") for row in workbook[sheet_name].iter_rows()}
                self.assertIn("GRAND TOTAL", labels)
                self.assertFalse(any(label.startswith("TOTAL R") for label in labels))
            self.assertEqual(detail["G1"].value, "* Product Display")
            self.assertEqual(detail["H1"].value, "Image")
            self.assertEqual(detail["G2"].value, "Yes")

            performance = workbook["Performance"]
            performance_headers = [
                performance.cell(5, column).value
                for column in range(1, performance.max_column + 1)
            ]
            self.assertEqual(
                performance_headers[:6],
                ["Region", "Dealer", "Telegram Name", "Name", "ID", "Commune"],
            )
            self.assertNotIn("Username", performance_headers)
            self.assertEqual(performance["D6"].value, "Mapped Tester")
            self.assertEqual(performance["E6"].value, "1")
            self.assertEqual(performance["F6"].value, 1)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
