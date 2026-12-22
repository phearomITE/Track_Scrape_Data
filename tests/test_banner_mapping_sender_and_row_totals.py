import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.parser import BannerItem, ParsedForm


class BannerMappingSenderAndTotalsTests(unittest.TestCase):
    def test_export_uses_mapping_through_18_aug_and_execution_from_19_aug(self):
        root = Path(__file__).resolve().parent.parent
        with tempfile.TemporaryDirectory() as directory:
            db = Database(Path(directory) / "tracking.db")
            db.upsert_group(9001, "Banner Mapping", "BM", "MAPPING", "BANNER_MAPPING")
            db.upsert_group(9002, "R1-CA1", "R1", "CA1", "EXECUTION")
            zone = ZoneInfo("Asia/Phnom_Penh")

            def save(group_id, message_id, day, banner):
                form = ParsedForm("CA1", f"Outlet {message_id}", "", "RT", banner)
                db.save_form(
                    group_id=group_id, message_id=message_id,
                    submitted_at=datetime(2026, 8, day, 8, 0, tzinfo=zone),
                    sender_id=123, sender_name="Tester", sender_username="",
                    region="R1", dealer="CA1", form=form,
                    items=[BannerItem("Wurkz", 1, banner)],
                    raw_text=f"Dealer: CA1\nBanner Type: {banner}",
                )

            save(9001, 111, 18, "Wurkz 1")  # authoritative historical source
            save(9002, 222, 18, "Wurkz 1")  # duplicate/wrong source for this date
            save(9001, 333, 19, "Wurkz 1")  # wrong source after the boundary
            save(9002, 444, 19, "Wurkz 1")  # authoritative live source

            output = Path(directory) / "banner.xlsx"
            export_excel(
                db, root / "templates" / "All Banner Tracking in Aug'26.xlsx",
                output, "2026-08-01", "2026-08-19",
            )
            wb = load_workbook(output, data_only=False)
            support = wb["_Banner_Formula_Data"]
            ids = {
                support.cell(row, 3).value
                for row in range(2, support.max_row + 1)
            }
            self.assertIn(111, ids)
            self.assertIn(444, ids)
            self.assertNotIn(222, ids)
            self.assertNotIn(333, ids)
            wb.close()

    def test_mapping_refresh_replaces_blank_sender_rows_and_keeps_exprez_total_one(self):
        root = Path(__file__).resolve().parent.parent
        with tempfile.TemporaryDirectory() as directory:
            db = Database(Path(directory) / "tracking.db")
            db.upsert_group(
                9001, "Banner Mapping", "BM", "MAPPING", "BANNER_MAPPING"
            )
            form = ParsedForm("KRG7", "Outlet", "", "RT", "EXPREZ 1")
            db.save_form(
                group_id=9001, message_id=12345,
                submitted_at=datetime(2026, 8, 8, 8, 0, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=778899, sender_name="Veong Thiv SO PUK7", sender_username="",
                region="R5", dealer="KRG7", form=form,
                items=[BannerItem("Exprez", 1, "EXPREZ 1")],
                raw_text="Dealer: KRG7\nBanner Type: EXPREZ 1",
            )
            output = Path(directory) / "banner.xlsx"
            export_excel(
                db, root / "templates" / "All Banner Tracking in Aug'26.xlsx",
                output, "2026-08-01", "2026-08-18",
            )
            wb = load_workbook(output, data_only=False)
            ws = wb["Deployed_Telegram"]
            headers = {str(c.value or "").strip(): c.column for c in ws[2]}
            rows = [r for r in range(3, ws.max_row + 1) if ws.cell(r, headers["Message ID"]).value == 12345]
            self.assertEqual(len(rows), 1)
            row = rows[0]
            self.assertEqual(ws.cell(row, headers["Sender"]).value, "Veong Thiv SO PUK7")
            self.assertTrue(str(ws.cell(row, headers["Exprez"]).value).startswith(
                "=IFERROR('_Banner_Formula_Data'!"
            ))
            self.assertEqual(ws.cell(row, 34).value, f"=SUM(S{row}:AG{row})")
            support = wb["_Banner_Formula_Data"]
            support_headers = {str(c.value or "").strip(): c.column for c in support[1]}
            support_rows = [
                r for r in range(2, support.max_row + 1)
                if support.cell(r, support_headers["Message ID"]).value == 12345
            ]
            self.assertEqual(len(support_rows), 1)
            support_row = support_rows[0]
            self.assertEqual(support.cell(support_row, support_headers["Exprez"]).value, 1)
            self.assertEqual(sum(
                support.cell(support_row, support_headers[label]).value or 0
                for label in ("CBC", "CB 4.4", "CB Black", "CB Lite", "C-Cola", "C-ED",
                              "C-Sport", "CB Wedding", "Dazz", "DAZZ ZERO", "Exprez",
                              "Wurkz Ice", "Wurkz", "Water", "IZE")
            ), 1)
            wb.close()

    def test_scraped_water_two_overrides_stale_hidden_water_twelve(self):
        root = Path(__file__).resolve().parent.parent
        with tempfile.TemporaryDirectory() as directory:
            db = Database(Path(directory) / "tracking.db")
            db.upsert_group(9001, "R1-PTM6", "R1", "PTM6")
            banner = "Water 1 2 Sport 1 m 2 CBC Cola 1 m"
            form = ParsedForm("PTM6", "Outlet", "", "ON", banner)
            db.save_form(
                group_id=9001, message_id=223475,
                submitted_at=datetime(2026, 8, 22, 8, 0, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=123, sender_name="Theara Yean", sender_username="",
                region="R1", dealer="PTM6", form=form,
                items=[
                    BannerItem("Water", 2, banner), BannerItem("C-Sport", 1, banner),
                    BannerItem("CBC", 1, banner), BannerItem("C-Cola", 1, banner),
                ],
                raw_text=f"Dealer: PTM6\nOutlet Type: ON\nBanner Type: {banner}",
            )
            first = Path(directory) / "first.xlsx"
            export_excel(db, root / "templates" / "All Banner Tracking in Aug'26.xlsx",
                         first, "2026-08-01", "2026-08-22")
            wb = load_workbook(first)
            support = wb["_Banner_Formula_Data"]
            headers = {str(c.value or "").strip(): c.column for c in support[1]}
            row = next(r for r in range(2, support.max_row + 1)
                       if support.cell(r, headers["Message ID"]).value == 223475)
            support.cell(row, headers["Water"], 12)
            wb.save(first)
            wb.close()

            second = Path(directory) / "second.xlsx"
            export_excel(db, first, second, "2026-08-01", "2026-08-22")
            wb = load_workbook(second, data_only=False)
            support = wb["_Banner_Formula_Data"]
            headers = {str(c.value or "").strip(): c.column for c in support[1]}
            row = next(r for r in range(2, support.max_row + 1)
                       if support.cell(r, headers["Message ID"]).value == 223475)
            self.assertEqual(support.cell(row, headers["Water"]).value, 2)
            expected = {"CBC": 1, "C-Cola": 1, "C-Sport": 1, "Water": 2}
            for label, quantity in expected.items():
                self.assertEqual(support.cell(row, headers[label]).value, quantity)
            wb.close()


if __name__ == "__main__":
    unittest.main()
