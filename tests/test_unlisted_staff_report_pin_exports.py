import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.outlet_visit import parse_outlet_visit
from banner_tracker.outlet_visit_exporter import export_outlet_visit
from banner_tracker.parser import ParsedForm
from banner_tracker.product_display_exporter import export_product_display


class UnlistedStaffReportPinExportTests(unittest.TestCase):
    def test_unlisted_sender_is_kept_only_with_report_and_pin(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            db = Database(root / "tracking.db")
            db.upsert_group(100, "CA1", "R1", "CA1", source_kind="EXECUTION")
            db.upsert_group(200, "Display Product", "PD", "DISPLAY", source_kind="PRODUCT_DISPLAY")

            report = (
                "Dealer: CA1\nOutlet Name: Unlisted Outlet\nOutlet Type: WS\n"
                "Emergency Outlet: Yes\nAttacking Stock:\nTour Program:\n"
                "Key Wholesale:\nWater:\nC Cola:\nIZE PET 300ML:\nIZE PET 1500ML:"
            )
            for message_id, has_pin in ((1, True), (2, False)):
                parsed = parse_outlet_visit(report).visit
                db.save_outlet_visit(
                    group_id=100, message_id=message_id,
                    submitted_at=datetime(2026, 8, 20, 8), sender_id=9000 + message_id,
                    sender_name=f"Unlisted SO {message_id}", sender_username="",
                    region="R1", dealer="CA1", visit=parsed, raw_text=report,
                )
                if has_pin:
                    with db.connect() as con:
                        con.execute(
                            "UPDATE outlet_visits SET latitude=11.55,longitude=104.91,gps_status='GPS_MATCHED' WHERE group_id=100 AND message_id=1"
                        )

            display = "Dealer: CA1\nOutlet Name: Display Unlisted\n* Product Display: Yes"
            for message_id, has_pin in ((11, True), (12, False)):
                db.save_form(
                    group_id=100, message_id=message_id,
                    submitted_at=datetime(2026, 8, 20, 9), sender_id=9100 + message_id,
                    sender_name=f"Unlisted SS {message_id}", sender_username="",
                    region="R1", dealer="CA1", form=ParsedForm(
                        dealer="CA1", outlet_name="Display Unlisted", phone="",
                        outlet_type="", banner_text="", product_display="Yes",
                    ), items=[], raw_text=display,
                )
                if has_pin:
                    with db.connect() as con:
                        con.execute(
                            "UPDATE banner_forms SET latitude=11.55,longitude=104.91,gps_status='GPS_MATCHED' WHERE group_id=100 AND message_id=11"
                        )

            outlet_output = root / "Outlet Visit.xlsx"
            export_outlet_visit(db, outlet_output, "2026-08-20", "2026-08-20", root / "missing.xlsx")
            outlet_wb = load_workbook(outlet_output, data_only=False)
            self.assertEqual(outlet_wb["Outlet_Visit"].max_row, 2)
            self.assertEqual(outlet_wb["Outlet_Visit"]["T2"].value, "Unlisted SO 1")
            self.assertEqual(outlet_wb["Detail Clean Data"].max_row, 2)
            daily_names = [outlet_wb["Daily Summary"].cell(r, 4).value for r in range(6, outlet_wb["Daily Summary"].max_row + 1)]
            self.assertIn("Unlisted SO 1", daily_names)
            self.assertNotIn("Unlisted SO 2", daily_names)
            by_date = outlet_wb["Summary By Date"]
            self.assertEqual(by_date["A4"].value, "WEEKLY PROGRESS")
            self.assertEqual(by_date["C7"].value, "Unlisted SO 1")
            self.assertEqual(by_date.cell(7, 46).value, 1)
            self.assertEqual(by_date.cell(4, 46).value, "=AT9")

            product_output = root / "Product Display.xlsx"
            with patch.object(db, "rebuild_product_display_gps_links", return_value={}):
                export_product_display(db, root / "missing-template.xlsx", product_output, "2026-08-20", "2026-08-20", root / "missing.xlsx")
            product_wb = load_workbook(product_output, data_only=False)
            detail_names = [product_wb["Detail"].cell(r, 16).value for r in range(2, 3)]
            self.assertEqual(detail_names, ["Unlisted SS 11"])
            performance_names = [product_wb["Performance"].cell(r, 3).value for r in range(6, 7)]
            self.assertEqual(performance_names, ["Unlisted SS 11"])


if __name__ == "__main__":
    unittest.main()
