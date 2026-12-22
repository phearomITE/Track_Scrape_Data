import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from banner_tracker.database import Database
from banner_tracker.parser import BannerNormalizer, ParsedForm


ROOT = Path(__file__).resolve().parents[1]


class Smr5MessageOverrideTests(unittest.TestCase):
    def setUp(self):
        self.normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")

    def test_same_generic_text_uses_verified_message_specific_result(self):
        dazz = self.normalizer.parse_for_record(
            "ចែ ហង្ស", "0314440121", 14.24114, 103.1249409, "soft drink 1"
        )
        ize = self.normalizer.parse_for_record(
            "ចែ ណាវី", "0978554466", 14.24434, 103.1243389, "soft drink 1"
        )
        self.assertEqual([(x.official_name, x.quantity) for x in dazz], [("Dazz", 1)])
        self.assertEqual([(x.official_name, x.quantity) for x in ize], [("IZE", 1)])
        self.assertEqual(
            self.normalizer.display_text_for_record(
                "ចែ ហង្ស", "0314440121", 14.24114, 103.1249409, "soft drink 1"
            ),
            "Dazz1",
        )

    def test_override_does_not_change_other_dealers(self):
        items = self.normalizer.parse_for_record(
            "Different Outlet", "0314440121", 14.24114, 103.1249409, "soft drink 1"
        )
        self.assertEqual([(x.official_name, x.quantity) for x in items], [("IZE", 1)])

    def test_verified_drink1_row_uses_identity_not_generic_message(self):
        items = self.normalizer.parse_for_record(
            "ទីន ស្រីអន", "0973765506", 14.10221618, 103.4090021, "Drink1"
        )
        self.assertEqual([(x.official_name, x.quantity) for x in items], [("IZE", 1)])

    def test_database_rebuild_uses_smr5_override(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Database(Path(directory) / "tracking.db")
            db.upsert_group(8, "R8-SMR5", "R8", "SMR5", "EXECUTION")
            form = ParsedForm("SMR5", "ចែ ហង្ស", "0314440121", "RT", "soft drink 1")
            db.save_form(
                group_id=8, message_id=141805,
                submitted_at=datetime(2026, 8, 19, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=1, sender_name="Sender", sender_username="",
                region="R8", dealer="SMR5", form=form,
                items=tuple(self.normalizer.parse(form.banner_text)), raw_text="",
            )
            with db.connect() as connection:
                connection.execute(
                    "UPDATE banner_forms SET latitude=?,longitude=? WHERE message_id=?",
                    (14.24114, 103.1249409, 141805),
                )
            db.rebuild_banner_details(self.normalizer, "2026-08-19", "2026-08-19")
            with db.connect() as connection:
                row = connection.execute(
                    "SELECT banner_name,quantity FROM banner_details WHERE message_id=141805"
                ).fetchone()
            self.assertEqual((row["banner_name"], row["quantity"]), ("Dazz", 1))


if __name__ == "__main__":
    unittest.main()
