import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.parser import BannerItem, ParsedForm


class RawEmptyBannerTests(unittest.TestCase):
    def test_raw_sheet_excludes_blank_dot_ellipsis_and_zero(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "test.db")
            sent = datetime(2026, 8, 12, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            values = [
                "", ".", "...", ".....", "0",
                "Beer:0/ Soft Drink:0/ Water: 0",
                "Beer... / Soft Drink: New Banner / Water: .........",
                "Dazz 1",
            ]
            for message_id, value in enumerate(values, 1):
                form = ParsedForm(
                    dealer="CA3", outlet_name=f"Outlet {message_id}", phone="",
                    outlet_type="DS", banner_text=value,
                    product_display="Yes" if not value else "",
                )
                items = [BannerItem("Dazz", 1, value)] if value == "Dazz 1" else []
                db.save_form(
                    group_id=-100, message_id=message_id, submitted_at=sent,
                    sender_id=10, sender_name="Test", sender_username="",
                    region="R1", dealer="CA3", form=form, items=items,
                    raw_text=f"Dealer: CA3\nBanner Type: {value}",
                )

            db.save_invalid_report(
                group_id=-101, message_id=20, submitted_at=sent,
                sender_id=11, sender_name="Test", sender_username="",
                region="R7", dealer="STR3", error_codes=["INVALID_BANNER"],
                error_message="placeholder", raw_text="Dealer: R7-STR3\nBanner Type: ...",
            )
            db.save_invalid_report(
                group_id=-101, message_id=21, submitted_at=sent,
                sender_id=11, sender_name="Test", sender_username="",
                region="R7", dealer="STR3", error_codes=["INVALID_BANNER"],
                error_message="unknown", raw_text="Dealer: R7-STR3\nBaner Type: New Banner X",
            )

            output = export_excel(db, root / "unused.xlsx", root / "result.xlsx",
                                  "2026-08-12", "2026-08-12")
            workbook = load_workbook(output, data_only=False)
            raw = workbook["Raw"]
            banner_values = [raw.cell(row, 7).value for row in range(2, raw.max_row + 1)]
            missing = workbook["GPS Missing"]
            missing_values = [missing.cell(row, 7).value for row in range(2, missing.max_row + 1)]
            workbook.close()

            self.assertEqual(banner_values, [])
            self.assertEqual(missing_values, ["Dazz 1", "New Banner X"])

    def test_posm_and_outlet_values_are_not_banner_raw_rows(self):
        from banner_tracker.parser import has_meaningful_banner_text

        excluded = [
            "RT", "T-shirt 1", "អាវយឺត1", "មួកប៉ារ៉េ 1",
            "Dealer: KDL1", "DS", "poster 1", "D.S", "មួកប៉ារ៉េ",
        ]
        for value in excluded:
            with self.subTest(value=value):
                self.assertFalse(has_meaningful_banner_text(value))


if __name__ == "__main__":
    unittest.main()
