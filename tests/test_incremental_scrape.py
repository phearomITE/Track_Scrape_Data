import asyncio
import sys
import tempfile
import types
import unittest
from datetime import datetime
from pathlib import Path
from types import MethodType, SimpleNamespace
from zoneinfo import ZoneInfo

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
from banner_tracker.parser import BannerNormalizer
from banner_tracker.telegram_service import TelegramBannerTracker
from banner_tracker.telegram_identity import (
    BANNER_ALL_SENDERS_BACKFILL_STATE,
    BANNER_FORWARDED_SENDER_BACKFILL_STATE,
)


class FakeMessage:
    def __init__(self, message_id, date):
        self.id = message_id
        self.date = date


class FakeClient:
    def __init__(self, messages, existing_ids=None):
        self.messages = messages
        self.existing_ids = set(existing_ids or [])
        self.calls = []

    async def get_messages(self, group_id, ids):
        self.calls.append(("get", group_id, ids))
        return FakeMessage(ids, datetime.now(ZoneInfo("UTC"))) if ids in self.existing_ids else None

    def iter_messages(self, group_id, **kwargs):
        self.calls.append(("iter", group_id, kwargs))

        async def generator():
            for message in self.messages.get(group_id, []):
                yield message

        return generator()


class IncrementalScrapeTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db = Database(Path(self.temp.name) / "tracker.db")
        self.settings = SimpleNamespace(timezone="Asia/Phnom_Penh", scrape_concurrency=2)

    async def asyncTearDown(self):
        self.temp.cleanup()

    def tracker(self, client):
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        tracker.settings = self.settings
        tracker.db = self.db
        tracker.client = client
        tracker._scrape_semaphore = asyncio.Semaphore(2)
        processed = []

        async def process_message(this, message, group, allow_group_alert=False):
            processed.append(message.id)
            return "IGNORED"

        tracker.process_message = MethodType(process_message, tracker)
        return tracker, processed

    async def test_execution_banner_uses_forwarded_from_as_sender(self):
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        message = SimpleNamespace(
            id=239385,
            sender_id=999,
            fwd_from=SimpleNamespace(from_id=None, from_name="BUNCHHEN (SO KTH2)"),
        )
        sender_id, sender_name, username = await tracker._report_sender(message)
        self.assertLess(sender_id, 0)
        self.assertEqual(sender_name, "BUNCHHEN (SO KTH2)")
        self.assertEqual(username, "")

    async def test_real_message_id_uses_min_id(self):
        self.db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
        cutoff = datetime(2026, 8, 18, 23, 59, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
        self.db.save_sync_checkpoint(group_id=1001, last_message_id=550, last_message_date=cutoff)
        new_message = FakeMessage(551, datetime(2026, 8, 19, 1, tzinfo=ZoneInfo("UTC")))
        client = FakeClient({1001: [new_message]}, existing_ids={550})
        tracker, processed = self.tracker(client)
        result = await tracker._incremental_group(dict(self.db.groups()[0]))
        self.assertEqual(processed, [551])
        self.assertEqual(result["messages"], 1)
        self.assertIn(("iter", 1001, {"min_id": 550, "reverse": True}), client.calls)
        self.assertEqual(self.db.sync_checkpoint(1001)["last_message_id"], 551)

    async def test_first_run_uses_fixed_date_cutoff_then_saves_real_id(self):
        self.db.upsert_group(1002, "R1-CA2 Execution Excellent", "R1", "CA2")
        cutoff = datetime(2026, 8, 18, 23, 59, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
        self.db.set_sync_checkpoint_exact(
            group_id=1002, last_message_id=0, last_message_date=cutoff,
            history_from=datetime(2026, 8, 1, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
            history_to=cutoff,
        )
        newer = FakeMessage(80, datetime(2026, 8, 19, 2, tzinfo=ZoneInfo("UTC")))
        older = FakeMessage(79, datetime(2026, 8, 18, 15, tzinfo=ZoneInfo("UTC")))
        client = FakeClient({1002: [newer, older]}, existing_ids=set())
        tracker, processed = self.tracker(client)
        result = await tracker._incremental_group(dict(self.db.groups()[0]))
        self.assertEqual(processed, [80])
        self.assertEqual(result["messages"], 1)
        self.assertIn(("iter", 1002, {}), client.calls)
        self.assertFalse(any(call[0] == "get" for call in client.calls))
        # The invalid imported ID is replaced with the real ID observed in the
        # Execution group, so the next run can use min_id efficiently.
        self.assertEqual(self.db.sync_checkpoint(1002)["last_message_id"], 80)

    async def test_guideline_sender_is_saved_for_banner_tracking(self):
        self.db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
        tracker = TelegramBannerTracker.__new__(TelegramBannerTracker)
        tracker.settings = SimpleNamespace(
            timezone="Asia/Phnom_Penh",
            gps_window_minutes=10,
            invalid_report_alert_mode="log",
        )
        tracker.db = self.db
        tracker.normalizer = BannerNormalizer(
            Path(__file__).resolve().parents[1] / "config" / "banner_aliases.json"
        )

        async def sender(this, _message):
            return 7001, "Bo Pisey-CE", ""

        tracker._sender = MethodType(sender, tracker)
        message = SimpleNamespace(
            id=551,
            date=datetime(2026, 8, 19, 2, tzinfo=ZoneInfo("UTC")),
            sender_id=7001,
            geo=None,
            raw_text=(
                "Dealer: CA1\nOutlet Name: Guide Outlet\nPhone: 0123\n"
                "Outlet Type: DS\nBanner Type: Dazz 1\nPOSM:\nPROGRAM:\n"
                "*Product Display:\n*Remark Issues:"
            ),
        )
        status = await TelegramBannerTracker.process_message(
            tracker, message, dict(self.db.groups()[0])
        )
        self.assertIn("FORM_SAVED", status)
        with self.db.connect() as connection:
            saved = connection.execute(
                "SELECT sender_name FROM banner_forms WHERE group_id=1001 AND message_id=551"
            ).fetchone()
        self.assertIsNotNone(saved)
        self.assertEqual(saved[0], "Bo Pisey-CE")

    async def test_old_database_runs_sender_recovery_only_once(self):
        self.db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
        cutoff = datetime(2026, 8, 20, 10, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
        self.db.save_sync_checkpoint(
            group_id=1001, last_message_id=550, last_message_date=cutoff
        )
        tracker, _ = self.tracker(FakeClient({1001: []}, existing_ids={550}))
        replay_calls = []

        async def replay(this, date_from, date_to, force=False):
            replay_calls.append((date_from.date().isoformat(), force))
            return {
                "groups": 1, "messages": 7, "forms": 2,
                "outlet_visits": 0, "locations": 0, "ignored": 5,
                "errors": 0, "skipped_groups": 0,
            }

        tracker.backfill = MethodType(replay, tracker)
        first = await tracker.sync_new_messages()
        second = await tracker.sync_new_messages()
        self.assertEqual(replay_calls, [("2026-08-19", True)])
        self.assertEqual(first["migration_messages"], 7)
        self.assertEqual(second["migration_messages"], 0)
        self.assertEqual(
            self.db.get_state(BANNER_ALL_SENDERS_BACKFILL_STATE), "complete"
        )
        self.assertEqual(
            self.db.get_state(BANNER_FORWARDED_SENDER_BACKFILL_STATE), "complete"
        )


if __name__ == "__main__":
    unittest.main()
