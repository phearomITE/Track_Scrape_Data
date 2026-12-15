import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.parser import BannerNormalizer, ParsedForm


ROOT = Path(__file__).resolve().parents[1]


class SummaryDirectRecalculationTests(unittest.TestCase):
    def test_new_rows_restore_live_summary_and_deployed_formulas(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            db = Database(root / "tracker.db")
            db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
            db.set_state("banner_base_through_date", "2026-08-18")
            normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")
            banner = "CBL 1, Dazz 2"
            form = ParsedForm("CA1", "New Outlet", "0123", "DS", banner)
            db.save_form(
                group_id=1001, message_id=9000001,
                submitted_at=datetime(2026, 8, 19, 9, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=77, sender_name="Person", sender_username="person",
                region="R1", dealer="CA1", form=form,
                items=normalizer.parse(banner),
                raw_text="Dealer: CA1\nOutlet Name: New Outlet\nBanner Type: CBL 1, Dazz 2",
            )
            with db.connect() as connection:
                connection.execute(
                    """UPDATE banner_forms SET latitude=11.5,longitude=104.9,
                       gps_status='GPS_MATCHED' WHERE group_id=1001 AND message_id=9000001"""
                )

            output = root / "output.xlsx"
            export_excel(
                db, ROOT / "templates" / "All Banner Tracking in Aug'26.xlsx",
                output, "2026-08-01", "2026-08-20",
            )
            workbook = load_workbook(output, data_only=False)
            summary = workbook["Banner(R1-R8)"]
            self.assertEqual(summary["C4"].value, "From 01/8/2026 ==>20/08/2026")
            self.assertIsInstance(summary["G7"].value, int)
            self.assertIsInstance(summary["BG7"].value, int)
            self.assertEqual(summary["BJ7"].value, summary["G7"].value)
            self.assertIsInstance(summary["AU7"].value, int)
            self.assertIsInstance(summary["M7"].value, int)
            self.assertIsInstance(summary["G81"].value, int)
            self.assertEqual(summary["BJ81"].value, summary["G81"].value)
            self.assertIsNone(summary["B1"].value)
            deployed = workbook["Deployed_Telegram"]
            final_row = deployed.max_row
            self.assertEqual(
                deployed.cell(final_row, 17).value,
                f'=IF($M{final_row}="","",TEXT($M{final_row},"dd"))',
            )
            self.assertTrue(
                deployed.cell(final_row, 22).value.startswith("=IFERROR('_Banner_Formula_Data'!")
            )
            self.assertTrue(
                deployed.cell(final_row, 27).value.startswith("=IFERROR('_Banner_Formula_Data'!")
            )
            self.assertEqual(deployed.cell(final_row, 34).value, f"=SUM(S{final_row}:AG{final_row})")
            support = workbook["_Banner_Formula_Data"]
            support_headers = {
                support.cell(1, column).value: column
                for column in range(1, support.max_column + 1)
            }
            support_rows = {
                support.cell(row, 1).value: row
                for row in range(2, support.max_row + 1)
            }
            key_row = support_rows["CA1|9000001"]
            self.assertEqual(support.cell(key_row, support_headers["CB Lite"]).value, 1)
            self.assertEqual(support.cell(key_row, support_headers["Dazz"]).value, 2)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
