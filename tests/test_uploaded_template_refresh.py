import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName

from banner_tracker.database import Database
from banner_tracker.exporter import (
    _monthly_dealer_targets, _refresh_banner_summary_values, export_excel,
)
from banner_tracker.parser import BannerItem, ParsedForm


class UploadedTemplateRefreshTests(unittest.TestCase):
    def test_monthly_target_formula_is_replaced_by_approved_target(self):
        workbook = Workbook()
        deployed = workbook.active
        deployed.title = "Deployed_Telegram"
        deployed.append([])
        deployed.append([
            "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone",
            "Banner", "POSM", "PROGRAM", "Latitude", "Longitude", "Has",
            "Message date", "Message ID", "Sender", "Raw", "Day", "Month",
            "CBC", "CB 4.4", "CB Black", "CB Lite", "C-Cola", "C-ED",
            "C-Sport", "CB Wedding", "Dazz", "DAZZ ZERO", "Exprez",
            "Wurkz Ice", "Wurkz", "Water", "IZE", "Total",
        ])
        summary = workbook.create_sheet("Banner(R1-R8)")
        for column, label in ((2, "Region"), (3, "Dealer"), (4, "TG"),
                              (7, "Total Usage MTD")):
            summary.cell(6, column, label)
        for day in range(1, 31):
            summary.cell(6, 12 + day, day)
        summary.cell(6, 44, "CBC")
        summary.cell(6, 45, "Total")
        summary.cell(7, 2, "R1")
        summary.cell(7, 3, "CA1")
        target_formula = "=SUMIFS('Sep''26'!$H:$H,'Sep''26'!$C:$C,$C7)"
        summary.cell(7, 4, target_formula)
        workbook.create_sheet("Sep'26")

        _refresh_banner_summary_values(workbook, "2026-09-30")

        self.assertIn("_Banner_Month_Targets", summary.cell(7, 4).value)
        targets = {r[0]: r[1] for r in workbook["_Banner_Month_Targets"].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(targets["CA1"], 40)

    def test_september_approved_target_total_is_2240(self):
        root = Path(__file__).resolve().parents[1]
        targets = _monthly_dealer_targets(
            root / "reference" / "Target_Banner_By_Dealer.xlsx", "2026-09-17"
        )
        self.assertEqual(len(targets), 65)
        self.assertEqual(sum(targets.values()), 2240)

    def test_deployed_sheet_uses_uploaded_34_column_structure(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            template = root / "template.xlsx"
            workbook = Workbook()
            deployed = workbook.active
            deployed.title = "Deployed_Telegram"
            deployed.append([])
            deployed.append([
                "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone",
                "Banner", "POSM", "PROGRAM", "Latitude", "Longitude", "Has",
                "Message date", "Message ID", "Sender", "Raw", "Day", "Month",
                "CBC", "CB 4.4", "CB Black", "CB Lite", "C-Cola", "C-ED",
                "C-Sport", "CB Wedding", "Dazz", "DAZZ ZERO", "Exprez",
                "Wurkz Ice", "Wurkz", "Water", "IZE", "Total",
            ])
            guideline_base = [None] * 34
            guideline_base[0] = 1
            guideline_base[1] = "R1"
            guideline_base[2] = "CA1"
            guideline_base[6] = "Dazz 5"
            guideline_base[12] = datetime(2026, 8, 10, 9)
            guideline_base[13] = 12
            guideline_base[14] = "LOEM Sovannvong"
            guideline_base[26] = 5
            guideline_base[33] = 5
            deployed.append(guideline_base)
            for name in ["Banner(R1-R8)", "Index", "Aug'26", "Data", "PO"]:
                workbook.create_sheet(name)
            workbook.defined_names.add(DefinedName("BrokenOldName", attr_text="#REF!"))
            workbook.defined_names.add(DefinedName("ValidName", attr_text="'Index'!$A$1"))
            workbook["Index"].defined_names.add(
                DefinedName("BrokenLocalName", attr_text="MATCH(#REF!,#REF!,0)")
            )
            workbook.save(template)

            db = Database(root / "tracker.db")
            db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
            form = ParsedForm("CA1", "Outlet", "0123", "DS", "CBL 1, Dazz 2")
            db.save_form(
                group_id=1001, message_id=55,
                submitted_at=datetime(2026, 8, 19, 9, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=77, sender_name="Person", sender_username="person",
                region="R1", dealer="CA1", form=form,
                items=[BannerItem("CB Lite", 1, "CBL 1"), BannerItem("Dazz", 2, "Dazz 2")],
                raw_text="Dealer: CA1\nOutlet Name: Outlet\nBanner Type: CBL 1, Dazz 2",
            )
            with db.connect() as connection:
                connection.execute(
                    """UPDATE banner_forms SET latitude=11.5,longitude=104.9,gps_status='GPS_MATCHED'
                       WHERE group_id=1001 AND message_id=55"""
                )
            output = root / "output.xlsx"
            export_excel(db, template, output, "2026-08-01", "2026-08-20")
            check = load_workbook(output, data_only=False)
            sheet = check["Deployed_Telegram"]
            self.assertEqual(sheet.max_column, 36)
            self.assertEqual(sheet.cell(2, 35).value, "Username")
            self.assertEqual(sheet.cell(2, 36).value, "Telegram ID")
            self.assertEqual(sheet.cell(4, 3).value, "CA1")
            self.assertTrue(sheet.cell(4, 22).value.startswith("=IFERROR('_Banner_Formula_Data'!"))
            self.assertTrue(sheet.cell(4, 27).value.startswith("=IFERROR('_Banner_Formula_Data'!"))
            self.assertEqual(sheet.cell(3, 34).value, "=SUM(S3:AG3)")
            self.assertEqual(sheet.cell(4, 34).value, "=SUM(S4:AG4)")
            self.assertEqual(sheet.cell(4, 17).value, '=IF($M4="","",TEXT($M4,"dd"))')
            self.assertEqual(sheet.cell(4, 18).value, '=IF($M4="","",TEXT($M4,"mmm"))')
            support = check["_Banner_Formula_Data"]
            self.assertEqual(support.sheet_state, "veryHidden")
            support_headers = {
                support.cell(1, column).value: column
                for column in range(1, support.max_column + 1)
            }
            support_rows = {
                support.cell(row, 1).value: row
                for row in range(2, support.max_row + 1)
            }
            key_row = support_rows["CA1|55"]
            self.assertEqual(support.cell(key_row, support_headers["CB Lite"]).value, 1)
            self.assertEqual(support.cell(key_row, support_headers["Dazz"]).value, 2)
            exported_senders = {
                sheet.cell(row, 15).value for row in range(3, sheet.max_row + 1)
            }
            self.assertIn("LOEM Sovannvong", exported_senders)
            visible = [ws.title for ws in check.worksheets if ws.sheet_state == "visible"]
            self.assertEqual(visible, [
                "Deployed_Telegram", "Banner(R1-R8)",
                "Duplicate Reports", "Outlet_GPS_Audit",
                "Performance_individual_Sales",
            ])
            self.assertNotIn("BrokenOldName", check.defined_names)
            self.assertIn("ValidName", check.defined_names)
            self.assertNotIn("BrokenLocalName", check["Index"].defined_names)
            check.close()

    def test_region_is_static_and_blank_filter_rows_are_removed(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            template = root / "template.xlsx"
            workbook = Workbook()
            deployed = workbook.active
            deployed.title = "Deployed_Telegram"
            deployed.append([])
            deployed.append([
                "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone",
                "Banner", "POSM", "PROGRAM", "Latitude", "Longitude", "Has",
                "Message date", "Message ID", "Sender", "Raw", "Day", "Month",
                "CBC", "CB 4.4", "CB Black", "CB Lite", "C-Cola", "C-ED",
                "C-Sport", "CB Wedding", "Dazz", "DAZZ ZERO", "Exprez",
                "Wurkz Ice", "Wurkz", "Water", "IZE", "Total",
            ])
            deployed.append([
                1, "=_xlfn.XLOOKUP($C3,Index!$L:$L,Index!$K:$K)", "CA1",
                "Outlet A", "DS", "0123", "Dazz 1", "", "", 11.5, 104.9,
                "Yes", datetime(2026, 8, 18, 9), 12, "Person", "Raw",
                "18", "Aug", None, None, None, None, None, None, None, None,
                1, None, None, None, None, None, None, 1,
            ])
            deployed.append([2, 0, None] + [None] * 31)
            deployed.append([3, "R9", "NOT65"] + [None] * 31)
            for name in ["Banner(R1-R8)", "Index", "Aug'26", "Data", "PO"]:
                workbook.create_sheet(name)
            workbook.save(template)

            db = Database(root / "tracker.db")
            output = root / "output.xlsx"
            export_excel(db, template, output, "2026-08-01", "2026-08-18")
            check = load_workbook(output, data_only=False)
            sheet = check["Deployed_Telegram"]
            self.assertEqual(sheet.max_row, 3)
            self.assertEqual(sheet["B3"].value, "R1")
            self.assertEqual(sheet["C3"].value, "CA1")
            self.assertEqual(sheet.auto_filter.ref, "A2:AJ3")
            check.close()

    def test_september_export_removes_august_template_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            template = root / "template.xlsx"
            workbook = Workbook()
            deployed = workbook.active
            deployed.title = "Deployed_Telegram"
            deployed.append([])
            deployed.append([
                "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone",
                "Banner", "POSM", "PROGRAM", "Latitude", "Longitude", "Has",
                "Message date", "Message ID", "Sender", "Raw", "Day", "Month",
                "CBC", "CB 4.4", "CB Black", "CB Lite", "C-Cola", "C-ED",
                "C-Sport", "CB Wedding", "Dazz", "DAZZ ZERO", "Exprez",
                "Wurkz Ice", "Wurkz", "Water", "IZE", "Total",
            ])
            deployed.append([
                1, "R1", "CA1", "August Outlet", "DS", "", "Dazz 1", "", "",
                11.5, 104.9, "Yes", datetime(2026, 8, 20, 9), 820, "Old Person",
                "Raw", "20", "Aug", *([None] * 16),
            ])
            for name in ["Banner(R1-R8)", "Index", "Aug'26", "Data", "PO"]:
                workbook.create_sheet(name)
            workbook.save(template)

            db = Database(root / "tracker.db")
            db.upsert_group(1001, "R1-CA1 Execution Excellent", "R1", "CA1")
            form = ParsedForm("CA1", "September Outlet", "0123", "DS", "Dazz 2")
            db.save_form(
                group_id=1001, message_id=901,
                submitted_at=datetime(2026, 9, 1, 9, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=77, sender_name="New Person", sender_username="newperson",
                region="R1", dealer="CA1", form=form,
                items=[BannerItem("Dazz", 2, "Dazz 2")],
                raw_text="Dealer: CA1\nOutlet Name: September Outlet\nBanner Type: Dazz 2",
            )
            with db.connect() as connection:
                connection.execute(
                    "UPDATE banner_forms SET latitude=11.5,longitude=104.9,"
                    "gps_status='GPS_MATCHED' WHERE group_id=1001 AND message_id=901"
                )

            output = root / "All Banner Tracking in Sep'26.xlsx"
            export_excel(db, template, output, "2026-09-01", "2026-09-01")
            check = load_workbook(output, data_only=False)
            sheet = check["Deployed_Telegram"]
            dates = [
                sheet.cell(row, 13).value
                for row in range(3, sheet.max_row + 1)
                if sheet.cell(row, 13).value is not None
            ]
            self.assertEqual([value.date() for value in dates], [date(2026, 9, 1)])
            self.assertEqual(sheet.cell(3, 4).value, "September Outlet")
            check.close()


if __name__ == "__main__":
    unittest.main()
