import ast
import tempfile
import unittest
import json
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook

from banner_tracker.database import Database
from banner_tracker.outlet_visit import parse_outlet_visit
from banner_tracker.report_gp_exporter import (
    _load_dealer_headcounts,
    _load_region_headcounts,
    export_report_gp,
)
from banner_tracker.staff_directory import normalize_sales_role


FORM = """Dealer: CA1
Outlet Name: Test Outlet
Phone: 080000000
Outlet Type: {outlet_type}
Emergency Outlet: 1
Attacking Stock: 1
Tour Program: 1
Key Wholesale: 1
Water: 1
C-Cola: 1
Ize PET 300mL: 1
Ize PET 1500mL: 1
*Remark Issues: {remark}"""


class ReportGpExportTests(unittest.TestCase):
    def test_reference_palette_is_applied_to_region_and_dealer_reports(self):
        from banner_tracker.report_gp_exporter import _apply_reference_report_palette
        from openpyxl import Workbook

        workbook = Workbook()
        region = workbook.active
        region.title = "Report GP"
        dealer = workbook.create_sheet("Report with Dealer")
        for sheet, data_end, total_row in ((region, 17, 18), (dealer, 74, 75)):
            _apply_reference_report_palette(sheet, 10, data_end, total_row)
            self.assertEqual(sheet["B5"].fill.fgColor.rgb, "00D9E2F3")
            self.assertEqual(sheet["B5"].font.sz, 20)
            for address in ("B6", "D6", "H6", "H7", "J7", "K7", "D8", "E8", "F8", "G8", "H8", "I8"):
                self.assertEqual(sheet[address].font.sz, 14, address)
            self.assertEqual(sheet["L6"].font.sz, 18)
            self.assertEqual(sheet["L7"].font.sz, 18)
            self.assertEqual(sheet["AR5"].fill.fgColor.rgb, "00FCE4D6")
            self.assertEqual(sheet["L8"].font.color.rgb, "0000B0F0")
            self.assertEqual(sheet["L8"].font.sz, 12)
            self.assertEqual(sheet["L9"].font.sz, 12)
            self.assertEqual(sheet["AB8"].font.color.rgb, "00FF0000")
            self.assertEqual(sheet["AF10"].font.color.type, "theme")
            self.assertEqual(sheet["AF10"].font.color.theme, 1)
            self.assertEqual(sheet["AJ10"].font.color.theme, 1)
            self.assertEqual(sheet["AN10"].font.color.theme, 1)
            self.assertEqual(sheet.cell(total_row, 2).fill.fgColor.rgb, "00FFE699")
            self.assertEqual(sheet.cell(total_row, 7).fill.fgColor.rgb, "0070AD47")

    def test_master_staff_rows_update_headcounts_and_exclude_goodbye(self):
        with tempfile.TemporaryDirectory() as folder:
            master = Path(folder) / "master.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "List_Name_ID"
            sheet.append([
                "ID", "Name", "Position", "P.number", "Telegram ID",
                "Region", "Status",
            ])
            sheet.append([1, "SO One", "Sales Officer", "", 101, "R1", "Active"])
            sheet.append([2, "SS One", "Sr. Sales Supervisor", "", 102, "R1", ""])
            sheet.append([3, "Left SO", "Sales Officer", "", 103, "R2", "Goodbye"])
            sheet.append([4, "New SO", "Sr. Sales Officer", "", 104, "R2", "Active"])
            workbook.save(master)
            workbook.close()

            headcounts = _load_region_headcounts(master)
            self.assertEqual(headcounts["R1"], {"SO": 1, "SS": 1})
            self.assertEqual(headcounts["R2"], {"SO": 1, "SS": 0})
            self.assertEqual(sum(row["SO"] for row in headcounts.values()), 2)
            self.assertEqual(sum(row["SS"] for row in headcounts.values()), 1)

    def test_master_list_position_rules_for_report_gp(self):
        self.assertEqual(normalize_sales_role("Sales Officer"), "SO")
        self.assertEqual(normalize_sales_role("Sr. Sales Officer"), "SO")
        self.assertEqual(normalize_sales_role("Sales Supervisor"), "SS")
        self.assertEqual(normalize_sales_role("Sr. Sales Supervisor"), "SS")
        project = Path(__file__).resolve().parents[1]
        headcounts = _load_region_headcounts(
            project / "templates" / "R1-R8-Master List.xlsx"
        )
        self.assertEqual(headcounts["R1"], {"SO": 32, "SS": 5})
        self.assertEqual(headcounts["R3"], {"SO": 36, "SS": 6})
        self.assertEqual(headcounts["R8"], {"SO": 11, "SS": 2})
        self.assertEqual(sum(row["SO"] for row in headcounts.values()), 197)
        self.assertEqual(sum(row["SS"] for row in headcounts.values()), 36)

    def test_dealer_headcounts_use_master_data_and_shared_assignments(self):
        with tempfile.TemporaryDirectory() as folder:
            master = Path(folder) / "master.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Master Data"
            sheet.append(["Region", "Dealer", "ID", "Name", "Position", "Status"])
            sheet.append(["R1", "CA1", 1, "SO One", "Sales Officer", "Active"])
            sheet.append([
                "R1", "CA1/CA2", 2, "Shared SS",
                "Sr. Sales Supervisor", "",
            ])
            sheet.append([
                "R1", "CA2", 3, "Departed SO",
                "Sr. Sales Officer", "Goodbye",
            ])
            workbook.save(master)
            workbook.close()

            headcounts = _load_dealer_headcounts(master)
            self.assertEqual(headcounts["CA1"], {"SO": 1, "SS": 1})
            self.assertEqual(headcounts["CA2"], {"SO": 0, "SS": 1})

    def test_report_gp_has_its_own_notebook(self):
        project = Path(__file__).resolve().parents[1]
        report_notebook = json.loads(
            (project / "Report_GP_Jupyter.ipynb").read_text(encoding="utf-8")
        )
        outlet_notebook = json.loads(
            (project / "Outlet_Visit_Jupyter.ipynb").read_text(encoding="utf-8")
        )
        report_source = "\n".join(
            "".join(cell.get("source", [])) for cell in report_notebook["cells"]
        )
        outlet_source = "\n".join(
            "".join(cell.get("source", [])) for cell in outlet_notebook["cells"]
        )
        self.assertIn("export_report_gp", report_source)
        self.assertIn("FORCE_LIVE_SCRAPE = True", report_source)
        self.assertRegex(report_source, r"REPORT_MONTH = '[0-9]{4}-[0-9]{2}'")
        self.assertIn("'Report with Dealer'", report_source)
        self.assertIn("len(dealer_codes) != 65", report_source)
        self.assertNotIn("export_report_gp", outlet_source)

    def test_report_gp_notebook_code_cells_have_valid_python_syntax(self):
        project = Path(__file__).resolve().parents[1]
        report_notebook = json.loads(
            (project / "Report_GP_Jupyter.ipynb").read_text(encoding="utf-8")
        )
        for cell_number, cell in enumerate(report_notebook["cells"], start=1):
            if cell.get("cell_type") != "code":
                continue
            source = "".join(cell.get("source", []))
            source = "\n".join(
                line
                for line in source.splitlines()
                if not line.lstrip().startswith(("%", "!"))
            )
            compile(
                source,
                f"Report_GP_Jupyter.ipynb:cell-{cell_number}",
                "exec",
                ast.PyCF_ALLOW_TOP_LEVEL_AWAIT,
                dont_inherit=True,
            )

    def test_report_gp_adds_products_staff_roles_and_uncombined_remarks(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            db = Database(root / "test.db")
            for message_id, telegram_id, outlet_type, remark in (
                (10, 636032685, "W/S", "first remark"),
                (11, 911545922, "d/s", "second remark"),
                (12, 636032685, "o/N", "third remark"),
                (13, 911545922, "R.T", "fourth remark"),
            ):
                raw = FORM.format(outlet_type=outlet_type, remark=remark)
                visit = parse_outlet_visit(raw).visit
                self.assertIsNotNone(visit)
                db.save_outlet_visit(
                    group_id=-100,
                    message_id=message_id,
                    submitted_at=datetime(2026, 8, 25, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                    sender_id=telegram_id,
                    sender_name=f"User {message_id}",
                    sender_username="",
                    region="R1",
                    dealer="CA1",
                    visit=visit,
                    raw_text=raw,
                )
            with db.connect() as connection:
                connection.execute(
                    """UPDATE outlet_visits SET latitude=11.5564,longitude=104.9282,
                       gps_status='GPS_MATCHED' WHERE message_id=11"""
                )

            project = Path(__file__).resolve().parents[1]
            output = root / "Report GP.xlsx"
            export_report_gp(
                db,
                output,
                "2026-08-25",
                "2026-08-25",
                project / "templates" / "Simple-Report GP.xlsx",
                project / "templates" / "R1-R8-Master List.xlsx",
            )

            workbook = load_workbook(output, data_only=False)
            self.assertEqual(workbook.sheetnames, [
                "Report GP", "Report with Dealer", "Remark Detail", "Pin Detail", "All_Sale_From_Telegram",
            ])
            report = workbook["Report GP"]
            self.assertEqual(report["D10"].value, 32)  # SO from master plan
            self.assertEqual(report["E10"].value, 5)   # SS from master plan
            self.assertIsNone(report["F10"].value)     # AL is user-editable
            self.assertEqual(report["G10"].value, "=D10+E10-F10")
            self.assertEqual(report["H10"].value, 1)
            self.assertEqual(report["I10"].value, 1)
            self.assertEqual(report["H7"].value, "Actual Visit Location")
            self.assertEqual(report["J7"].value, "# Outlets Visit\nBased on Report")
            self.assertEqual(report["K7"].value, "Average #\nof Outlets Visit")
            self.assertTrue(report["J7"].alignment.wrap_text)
            self.assertTrue(report["K7"].alignment.wrap_text)
            self.assertGreaterEqual(report.column_dimensions["J"].width, 18)
            self.assertGreaterEqual(report.column_dimensions["K"].width, 17)
            # Only the one form with a matched map pin is a counted visit.
            self.assertEqual(report["J10"].value, 1)
            self.assertEqual(report["K10"].value, "=IFERROR(J10/G10,0)")
            self.assertEqual(report["K10"].number_format, "0")
            self.assertEqual(report["H18"].value, 1)
            self.assertEqual(report["I18"].value, 1)
            for start in ("L", "P", "T", "X", "AB", "AF", "AJ", "AN"):
                column = report[start + "9"].column
                self.assertEqual(
                    [report.cell(9, column + offset).value for offset in range(4)],
                    ["WS", "Retail", "DS", "ON"],
                )
                self.assertEqual(
                    [report.cell(10, column + offset).value for offset in range(4)],
                    [1, 1, 1, 1],
                )
            self.assertEqual(report["AF8"].value, "C-Cola")
            self.assertEqual(report["AJ8"].value, "Ize PET 300mL")
            self.assertEqual(report["AN8"].value, "Ize PET 1500mL")
            self.assertEqual(report["AQ18"].value, "=SUM(AQ10:AQ17)")
            self.assertEqual(report["AR5"].value, "REMARK")
            self.assertIn("Attendance fallback unavailable: NOT_SCANNED", report["AR10"].value)
            self.assertNotIn("WS/DS", [report.cell(9, column).value for column in range(12, 44)])
            dealer_report = workbook["Report with Dealer"]
            self.assertEqual(dealer_report.max_row, 75)
            self.assertEqual(dealer_report["B10"].value, "R1")
            self.assertEqual(dealer_report["C10"].value, "CA1")
            self.assertEqual(dealer_report["D10"].value, 3)
            self.assertEqual(dealer_report["E10"].value, 1)
            self.assertEqual(dealer_report["G10"].value, "=D10+E10-F10")
            self.assertEqual(dealer_report["H10"].value, 1)
            self.assertEqual(dealer_report["I10"].value, 1)
            self.assertEqual(dealer_report["J10"].value, 1)
            self.assertEqual(dealer_report["K10"].value, "=IFERROR(J10/G10,0)")
            self.assertTrue(dealer_report["J7"].alignment.wrap_text)
            self.assertTrue(dealer_report["K7"].alignment.wrap_text)
            self.assertEqual(dealer_report["H75"].value, 1)
            self.assertEqual(dealer_report["I75"].value, 1)
            self.assertEqual(dealer_report["B75"].value, "Grand Total")
            self.assertEqual(dealer_report["D75"].value, "='Report GP'!D18")
            self.assertEqual(dealer_report["E75"].value, "='Report GP'!E18")
            self.assertEqual(dealer_report["G75"].value, "=D75+E75-F75")
            self.assertEqual(dealer_report["AQ75"].value, "=SUM(AQ10:AQ74)")
            remarks = workbook["Remark Detail"]
            self.assertEqual(remarks.max_row, 5)
            self.assertEqual(remarks["H2"].value, "first remark")
            self.assertEqual(remarks["H3"].value, "second remark")
            self.assertNotIn(" | ", remarks["H2"].value)
            self.assertEqual(workbook["Pin Detail"].max_row, 2)
            self.assertEqual(report["J10"].value, workbook["Pin Detail"].max_row - 1)
            self.assertEqual(dealer_report["J10"].value, workbook["Pin Detail"].max_row - 1)
            workbook.close()

    def test_report_gp_preserves_manual_al_values(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            db = Database(root / "test.db")
            project = Path(__file__).resolve().parents[1]
            output = root / "Report GP.xlsx"
            arguments = (
                db, output, "2026-08-25", "2026-08-25",
                project / "templates" / "Simple-Report GP.xlsx",
                project / "templates" / "R1-R8-Master List.xlsx",
            )
            export_report_gp(*arguments)
            workbook = load_workbook(output)
            workbook["Report GP"]["F10"] = 2
            workbook["Report with Dealer"]["F10"] = 1
            workbook.save(output)
            workbook.close()

            export_report_gp(*arguments)
            workbook = load_workbook(output, data_only=False)
            self.assertEqual(workbook["Report GP"]["F10"].value, 2)
            self.assertEqual(workbook["Report with Dealer"]["F10"].value, 1)
            self.assertEqual(workbook["Report GP"]["G10"].value, "=D10+E10-F10")
            workbook.close()

    def test_location_grand_totals_are_global_distinct_not_row_sums(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            boundary = root / "reference" / "CambodiaCommuneBoundaries.geojson"
            boundary.parent.mkdir(parents=True)
            boundary.write_text(json.dumps({
                "type": "FeatureCollection",
                "features": [{
                    "type": "Feature",
                    "properties": {
                        "ADM3_PCODE": "KH010201", "ADM3_EN": "Banteay Neang",
                        "ADM2_EN": "Mongkol Borei", "ADM1_EN": "Banteay Meanchey",
                    },
                    "geometry": {"type": "Polygon", "coordinates": [[
                        [102.9, 13.5], [103.1, 13.5], [103.1, 13.7],
                        [102.9, 13.7], [102.9, 13.5],
                    ]]},
                }],
            }), encoding="utf-8")
            db = Database(root / "data" / "tracker.db")
            visit = parse_outlet_visit(FORM.format(outlet_type="DS", remark="")).visit
            for message_id, region, dealer in (
                (41, "R1", "CA1"),
                (42, "R2", "KDL1"),
            ):
                db.save_outlet_visit(
                    group_id=-100, message_id=message_id,
                    submitted_at=datetime(
                        2026, 8, 25, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh")
                    ),
                    sender_id=636032685, sender_name="Cheat Un",
                    sender_username="Cheatun_SS", region=region, dealer=dealer,
                    visit=visit, raw_text=FORM.format(outlet_type="DS", remark=""),
                )
                with db.connect() as connection:
                    connection.execute(
                        "UPDATE outlet_visits SET latitude=13.6,longitude=103.0,"
                        "gps_status='GPS_MATCHED' WHERE group_id=-100 AND message_id=?",
                        (message_id,),
                    )
            project = Path(__file__).resolve().parents[1]
            output = root / "Report GP.xlsx"
            export_report_gp(
                db, output, "2026-08-25", "2026-08-25",
                project / "templates" / "Simple-Report GP.xlsx",
                project / "templates" / "R1-R8-Master List.xlsx",
            )
            workbook = load_workbook(output, data_only=False)
            report = workbook["Report GP"]
            dealer_report = workbook["Report with Dealer"]
            self.assertEqual((report["H10"].value, report["I10"].value), (1, 1))
            self.assertEqual((report["H11"].value, report["I11"].value), (1, 1))
            self.assertEqual((report["H18"].value, report["I18"].value), (1, 1))
            self.assertEqual((dealer_report["H75"].value, dealer_report["I75"].value), (1, 1))
            self.assertIsNotNone(report["H18"].comment)
            workbook.close()

    def test_report_gp_counts_unique_official_commune_not_pin_count(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            boundary = root / "reference" / "CambodiaCommuneBoundaries.geojson"
            boundary.parent.mkdir(parents=True)
            boundary.write_text(json.dumps({
                "type": "FeatureCollection",
                "features": [{
                    "type": "Feature",
                    "properties": {
                        "ADM3_PCODE": "KH010201", "ADM3_EN": "Banteay Neang",
                        "ADM2_EN": "Mongkol Borei", "ADM1_EN": "Banteay Meanchey",
                    },
                    "geometry": {"type": "Polygon", "coordinates": [[
                        [102.9, 13.5], [103.1, 13.5], [103.1, 13.7],
                        [102.9, 13.7], [102.9, 13.5],
                    ]]},
                }],
            }), encoding="utf-8")
            db = Database(root / "data" / "tracker.db")
            visit = parse_outlet_visit(FORM.format(outlet_type="DS", remark="")).visit
            for message_id, latitude, longitude in (
                (31, 13.55, 102.95), (32, 13.65, 103.05),
            ):
                db.save_outlet_visit(
                    group_id=-100, message_id=message_id,
                    submitted_at=datetime(2026, 8, 25, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                    sender_id=636032685, sender_name="Cheat Un",
                    sender_username="Cheatun_SS", region="R1", dealer="CA1",
                    visit=visit, raw_text=FORM.format(outlet_type="DS", remark=""),
                )
                with db.connect() as connection:
                    connection.execute(
                        "UPDATE outlet_visits SET latitude=?,longitude=?,gps_status='GPS_MATCHED' "
                        "WHERE group_id=-100 AND message_id=?",
                        (latitude, longitude, message_id),
                    )
            project = Path(__file__).resolve().parents[1]
            output = root / "Report GP.xlsx"
            export_report_gp(
                db, output, "2026-08-25", "2026-08-25",
                project / "templates" / "Simple-Report GP.xlsx",
                project / "templates" / "R1-R8-Master List.xlsx",
            )
            workbook = load_workbook(output, data_only=False)
            self.assertEqual(workbook["Report GP"]["I10"].value, 1)
            pins = workbook["Pin Detail"]
            self.assertEqual(pins.max_row, 3)
            self.assertEqual(pins["M2"].value, "Banteay Neang")
            self.assertEqual(pins["N2"].value, pins["N3"].value)
            self.assertEqual(pins["O1"].value, "Link Map")
            self.assertIsNone(pins["O2"].hyperlink)
            self.assertEqual(
                pins["O2"].value,
                '=HYPERLINK("https://www.google.com/maps?q=13.55,102.95","Open Map")',
            )
            workbook.close()


if __name__ == "__main__":
    unittest.main()
