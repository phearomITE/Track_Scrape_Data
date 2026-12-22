import asyncio
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from zoneinfo import ZoneInfo

from banner_tracker.database import Database
from banner_tracker.parser import BannerNormalizer
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker


MULTI_TRACK_REPORT = """Dealer: CA1
Outlet Name: Test Outlet
Phone: 012345678
Outlet Type: WS
Banner Type: Water1
Emergency Outlet: Yes
Attacking Stock:
Tour Program:
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
*Product Display:
*Remark Issues:"""

DAY19_CKS1_REPORT = """Dealer: CKS1
Outlet Name:
Phone:
Outlet :
Banner Type: c-sport2/Exprezz 2/wurkz 2
POSM:
PROGRAM:
Emergency Outlet:
Attacking Stock Outlet:
Tour Program Outlet:
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display :
*Remark Issues:"""


class TrackSpecificScrapeTests(unittest.TestCase):
    def _run_track(self, track: str) -> tuple[int, int]:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "tracking.db")
            settings = Settings.load(require_telegram=False)
            tracker = object.__new__(TelegramBannerTracker)
            tracker.settings = settings
            tracker.db = db
            tracker.normalizer = BannerNormalizer(settings.aliases_path)
            tracker._sender_cache = {}
            sender = SimpleNamespace(
                id=99, first_name="Test", last_name="User",
                title="", username="tester",
            )
            message = SimpleNamespace(
                id=700,
                date=datetime(2026, 8, 21, 9, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                geo=None,
                raw_text=MULTI_TRACK_REPORT,
                sender_id=99,
                sender=sender,
                reply_to=None,
            )
            status = asyncio.run(tracker.process_message(
                message,
                {"group_id": 101, "region": "R1", "dealer": "CA1"},
                track=track,
            ))
            with db.connect() as con:
                banner_rows = con.execute("SELECT COUNT(*) FROM banner_forms").fetchone()[0]
                outlet_rows = con.execute("SELECT COUNT(*) FROM outlet_visits").fetchone()[0]
            if track == "BANNER":
                self.assertIn("FORM_SAVED", status)
            else:
                self.assertIn("OUTLET_VISIT_SAVED", status)
            return banner_rows, outlet_rows

    def test_banner_track_does_not_write_outlet_visit(self):
        self.assertEqual(self._run_track("BANNER"), (1, 0))

    def test_outlet_visit_track_does_not_write_banner(self):
        self.assertEqual(self._run_track("OUTLET_VISIT"), (0, 1))

    def test_blank_outlet_day19_caption_is_saved_for_banner_review(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "tracking.db")
            settings = Settings.load(require_telegram=False)
            tracker = object.__new__(TelegramBannerTracker)
            tracker.settings = settings
            tracker.db = db
            tracker.normalizer = BannerNormalizer(settings.aliases_path)
            tracker._sender_cache = {}
            message = SimpleNamespace(
                id=89590,
                date=datetime(2026, 8, 19, 16, 29, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                geo=None,
                raw_text=DAY19_CKS1_REPORT,
                sender_id=99,
                sender=SimpleNamespace(
                    id=99, first_name="Khy", last_name="Chandea",
                    title="", username="",
                ),
                reply_to=None,
            )
            status = asyncio.run(tracker.process_message(
                message,
                {"group_id": 808, "region": "R8", "dealer": "CKS1"},
                track="BANNER",
            ))
            self.assertIn("FORM_SAVED", status)
            self.assertIn("INVALID_REPORT", status)
            with db.connect() as con:
                form = con.execute(
                    "SELECT original_banner_text,parse_status FROM banner_forms"
                ).fetchone()
                details = con.execute(
                    "SELECT banner_name,quantity FROM banner_details ORDER BY banner_name"
                ).fetchall()
            self.assertEqual(form["original_banner_text"], "c-sport2/Exprezz 2/wurkz 2")
            self.assertEqual(form["parse_status"], "NEED_REVIEW")
            self.assertEqual(
                [(row["banner_name"], row["quantity"]) for row in details],
                [("C-Sport", 2), ("Exprez", 2), ("Wurkz", 2)],
            )


if __name__ == "__main__":
    unittest.main()
