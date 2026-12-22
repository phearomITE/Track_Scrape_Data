import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path

from banner_tracker.database import Database


class SyncCheckpointTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db = Database(Path(self.temp.name) / "tracker.db")
        self.db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")

    def tearDown(self):
        self.temp.cleanup()

    def test_completed_history_range_is_resumable(self):
        start = datetime(2026, 8, 1, tzinfo=timezone.utc)
        end = datetime(2026, 8, 19, tzinfo=timezone.utc)
        self.db.save_sync_checkpoint(
            group_id=1001, last_message_id=550, last_message_date=end,
            history_from=start, history_to=end, history_complete=True,
        )
        self.assertTrue(self.db.history_is_complete(1001, start, end))
        self.assertEqual(self.db.sync_checkpoint(1001)["last_message_id"], 550)

    def test_checkpoint_never_moves_backwards(self):
        self.db.save_sync_checkpoint(group_id=1001, last_message_id=550)
        self.db.save_sync_checkpoint(group_id=1001, last_message_id=400)
        self.assertEqual(self.db.sync_checkpoint(1001)["last_message_id"], 550)


if __name__ == "__main__":
    unittest.main()
