import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from banner_tracker.base_importer import import_excel_base, resolve_manual_base_path
from banner_tracker.database import Database
from banner_tracker.parser import BannerNormalizer
from banner_tracker.telegram_identity import BANNER_ALL_SENDERS_BACKFILL_STATE


ROOT = Path(__file__).resolve().parents[1]


class ManualBaseContinueTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.db = Database(self.root / "tracker.db")
        self.db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
        self.db.upsert_group(1002, "R1-CA2 Execution Excellent", "R1", "CA2")
        self.normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")

    def tearDown(self):
        self.temp.cleanup()

    def make_base(self, path: Path):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Deployed_Telegram"
        sheet.append([
            "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone",
            "Banner", "POSM", "PROGRAM", "Latitude", "Longitude", "Has",
            "Message date", "Message ID", "Sender", "Raw",
        ])
        sheet.append([
            1, "R1", "CA1", "Outlet A", "DS", "0123", "CBL 1", "", "",
            11.5, 104.9, "Yes", "2026-08-18T10:00:00+07:00", 550, "@one",
            "Dealer: CA1\nOutlet Name: Outlet A\nBanner Type: CBL 1",
        ])
        sheet.append([
            2, "R1", "CA2", "Outlet B", "DS", "0456", "Exprez 1m", "", "",
            11.6, 104.8, "Yes", "2026-08-18T11:00:00+07:00", "", "@two",
            "Dealer: CA2\nOutlet Name: Outlet B\nBanner Type: Exprez 1m",
        ])
        sheet.append([
            3, "R1", "CA1", "Guideline Outlet", "DS", "0789", "Dazz 1", "", "",
            11.7, 104.7, "Yes", "2026-08-18T12:00:00+07:00", 551, "Bo Pisey-CE",
            "Dealer: CA1\nOutlet Name: Guideline Outlet\nBanner Type: Dazz 1",
        ])
        workbook.save(path)

    def test_auto_detects_the_only_excel_file(self):
        manual = self.root / "manual_base"
        manual.mkdir()
        candidate = manual / "base_example.xlsx"
        candidate.write_bytes(b"placeholder")
        self.assertEqual(resolve_manual_base_path(None, manual), candidate)

    def test_empty_manual_folder_uses_packaged_aug26_template(self):
        manual = self.root / "manual_base"
        template = self.root / "templates" / "All Banner Tracking in Aug'26.xlsx"
        manual.mkdir()
        template.parent.mkdir()
        template.write_bytes(b"packaged base")
        self.assertEqual(resolve_manual_base_path(None, manual), template)

    def test_manual_base_still_has_priority_over_packaged_template(self):
        manual = self.root / "manual_base"
        template = self.root / "templates" / "All Banner Tracking in Aug'26.xlsx"
        manual.mkdir()
        template.parent.mkdir()
        template.write_bytes(b"packaged base")
        preferred = manual / "base.xlsx"
        preferred.write_bytes(b"manual base")
        self.assertEqual(resolve_manual_base_path(None, manual), preferred)

    def test_import_uses_fixed_18_aug_cutoff_for_every_group(self):
        base = self.root / "base.xlsx"
        self.make_base(base)
        # Simulate the polluted database produced by an older continuation run.
        with self.db.connect() as connection:
            connection.execute(
                """INSERT INTO sync_checkpoints(group_id,last_message_id,last_message_date,
                   history_complete,updated_at) VALUES(1001,999999,'2026-08-20T00:00:00+07:00',1,'now')"""
            )
        first = import_excel_base(
            self.db, self.normalizer, base, "2026-08-01", "2026-08-18",
            reset_existing=True,
        )
        second = import_excel_base(
            self.db, self.normalizer, base, "2026-08-01", "2026-08-18"
        )
        self.assertEqual(first["groups_with_message_id_checkpoints"], 0)
        self.assertEqual(first["groups_with_date_fallback"], 2)
        self.assertEqual(first["continuation_starts"], "2026-08-19")
        self.assertEqual(second["groups_with_checkpoints"], 2)
        status = self.db.base_status()
        self.assertEqual(status["forms"], 3)
        self.assertEqual(status["groups_with_checkpoints"], 2)
        self.assertEqual(status["groups_with_message_id_checkpoints"], 0)
        self.assertEqual(status["groups_with_date_fallback"], 2)
        with self.db.connect() as connection:
            ca2_id = connection.execute(
                "SELECT message_id FROM banner_forms WHERE dealer='CA2'"
            ).fetchone()[0]
            guideline_count = connection.execute(
                "SELECT COUNT(*) FROM banner_forms WHERE sender_name='Bo Pisey-CE'"
            ).fetchone()[0]
        self.assertLess(ca2_id, 0)
        self.assertEqual(guideline_count, 1)
        self.assertEqual(self.db.sync_checkpoint(1001)["last_message_id"], 0)
        self.assertEqual(self.db.sync_checkpoint(1002)["last_message_id"], 0)
        self.assertTrue(
            self.db.sync_checkpoint(1001)["last_message_date"].startswith("2026-08-18T23:59:59")
        )
        self.assertEqual(self.db.get_state("banner_base_through_date"), "2026-08-18")
        self.assertEqual(
            self.db.get_state(BANNER_ALL_SENDERS_BACKFILL_STATE), "complete"
        )

    def test_import_ignores_zero_region_and_uses_dealer_mapping(self):
        base = self.root / "base.xlsx"
        self.make_base(base)
        workbook = __import__("openpyxl").load_workbook(base)
        workbook["Deployed_Telegram"]["B2"] = 0
        workbook.save(base)
        workbook.close()
        import_excel_base(
            self.db, self.normalizer, base, "2026-08-01", "2026-08-18",
            reset_existing=True,
        )
        with self.db.connect() as connection:
            region = connection.execute(
                "SELECT region FROM banner_forms WHERE dealer='CA1' LIMIT 1"
            ).fetchone()[0]
        self.assertEqual(region, "R1")


if __name__ == "__main__":
    unittest.main()
