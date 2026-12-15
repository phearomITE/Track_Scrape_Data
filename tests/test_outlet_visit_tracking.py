import tempfile
import unittest
import json
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from banner_tracker.database import Database
from banner_tracker.outlet_visit import (
    METRICS,
    _binary_quantity,
    normalize_outlet_type,
    parse_outlet_visit,
)
from banner_tracker.outlet_visit_exporter import export_outlet_visit


FORM = """Dealer: CA1
Outlet Name: Test Outlet
Phone :080000000
Outlet Type: WS
Banner Type:
PROGRAM:
EmergencyOutlet 1
attacking stock:2
TOURPROGRAM=3
key wholesale 4
water:5
c cola 6
IZEPET300ML:7
ize pet 1500ml 8
* Product Display :
*Remark Issues: CBB CB Exprez melon, Dazz, Wurkz Ize, .CW លក់យឺត.អត់មាន C.cola"""


class OutletVisitTrackingTests(unittest.TestCase):
    def test_tolerant_labels_and_values(self):
        result = parse_outlet_visit(FORM)
        self.assertTrue(result.is_candidate)
        self.assertIsNotNone(result.visit)
        self.assertEqual(result.visit.parse_status, "OK")
        self.assertEqual(result.visit.quantities, {
            "emergency_outlet": 1, "attacking_stock": 1, "tour_program": 1,
            "key_wholesale": 1, "water": 1, "c_cola": 1,
            "ize_pet_300ml": 1, "ize_pet_1500ml": 1,
        })
        self.assertIn("CBB CB Exprez melon", result.visit.remark_issues)

    def test_emergency_outle_typo_with_or_without_separator(self):
        for label in (
            "Emergency Outle : 1",
            "Emergency Outle 1",
            "emergency outle:yes",
            r"* Emergency Outle \: 2",
        ):
            with self.subTest(label=label):
                report = FORM.replace("EmergencyOutlet 1", label)
                visit = parse_outlet_visit(report).visit
                self.assertIsNotNone(visit)
                self.assertEqual(visit.quantities["emergency_outlet"], 1)


    def test_binary_cleaning_all_outlet_negative_forms(self):
        zero_values = [
            "No", "NO", "no", "N", "n", "O", "o",
            "0", "0.0", "False",
            "Outlet: No", r"Outlet\:No",
            "Outlet: NO", r"Outlet\:NO",
            "Outlet: o", r"Outlet\:o",
            r"Outlet\: No", r"Outlet\ : No",
            r"Outlet\\:No", r"Outlet\\\:No",
            r"Outlet\\\:NO", r"Outlet\\\:o",
            "Outlet:", "Outlet :", r"Outlet\:",
            r"Outlet\\:", r"Outlet\\\:",
        ]
        for raw in zero_values:
            with self.subTest(raw=raw):
                self.assertEqual(_binary_quantity(raw)[0], 0)

    def test_binary_cleaning_positive_forms(self):
        one_values = [
            "Yes", "Y", "True", "1", "1.0",
            "2", "100", "Gold", "GT-ON",
        ]
        for raw in one_values:
            with self.subTest(raw=raw):
                self.assertEqual(_binary_quantity(raw)[0], 1)

    def test_outlet_type_variants_are_canonical(self):
        cases = {
            "WS": "WS", "ws": "WS", "W/S": "WS", "W.S": "WS",
            "Wholesale": "WS", "w/s": "WS",
            "Retail": "Retail", "R/T": "Retail", "r.t": "Retail", "RT": "Retail",
            "RE": "Retail", "R-Eat": "Retail", "Retial": "Retail", "RT(24h)": "Retail",
            "DS": "DS", "D/S": "DS", "d.s": "DS", "D S": "DS",
            "Drink Shop": "DS", "Drink shop": "DS", "Da": "DS",
            "ON": "ON", "o/N": "ON", "o.n": "ON", "on": "ON",
            "GT On": "ON", "GT-on": "ON", "Horeca": "ON", "Horica": "ON",
            "local eat": "ON", "Outlet 24h": "ON", "Sport Club": "ON",
            "Sports Club": "ON",
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(normalize_outlet_type(raw), expected)

    def test_banner_form_is_not_outlet_visit(self):
        text = "Dealer: CA1\nOutlet Name: X\nOutlet Type: DS\nBanner Type: Water1,C-Cola1"
        self.assertFalse(parse_outlet_visit(text).is_candidate)

    def test_blank_values_do_not_consume_the_next_field_label(self):
        text = """Dealer: CA8
Outlet Name: Che Ka
Outlet Type: WS
Emergency Outlet:
Attacking Stock:
Tour Program:
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display: Yes"""
        visit = parse_outlet_visit(text).visit
        self.assertIsNotNone(visit)
        self.assertEqual(visit.raw_values, {key: "" for key, _label, _aliases in METRICS})
        self.assertEqual(sum(visit.quantities.values()), 0)

    def test_database_and_summary_by_date_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); db=Database(root/"test.db"); visit=parse_outlet_visit(FORM).visit
            db.save_outlet_visit(
                group_id=-100,message_id=10,
                submitted_at=datetime(2026,8,18,8,tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=99,sender_name="Tester",sender_username="tester",
                region="R1",dealer="CA1",visit=visit,raw_text=FORM,
            )
            db.save_outlet_visit(
                group_id=-100,message_id=11,
                submitted_at=datetime(2026,8,17,8,tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=99,sender_name="Tester",sender_username="tester",
                region="R1",dealer="CA1",visit=visit,raw_text=FORM,
            )
            # Completed-export rule: both reports have a matched Telegram pin.
            with db.connect() as con:
                con.execute(
                    "UPDATE outlet_visits SET latitude=11.55,longitude=104.91,gps_status='GPS_MATCHED' "
                    "WHERE group_id=-100 AND message_id IN (10,11)"
                )
            output=export_outlet_visit(db,root/"outlet.xlsx","2026-08-01","2026-08-18")
            wb=load_workbook(output,data_only=False,read_only=False)
            self.assertEqual(wb.sheetnames,[
                "Outlet_Visit", "Detail Clean Data", "Summary", "Daily Summary", "Summary By Date",
            ])
            self.assertNotIn("Raw Data", wb.sheetnames)
            ws=wb["Outlet_Visit"]
            self.assertEqual(ws.max_row,3)
            self.assertEqual(ws.cell(2,7).value, "CBB CB Exprez melon, Dazz, Wurkz Ize, .CW លក់យឺត.អត់មាន C.cola")
            self.assertEqual([ws.cell(2,c).value for c in range(8,16)],[1,1,1,1,1,1,1,1])
            summary = wb["Summary"]
            self.assertEqual([summary.cell(5, col).value for col in range(1, 12)], [
                "Region", "Dealer", "Emergency Outlet", "Attacking Stock", "Tour Program",
                "Key Wholesale", "Water", "C-Cola", "Ize PET 300mL", "Ize PET 1500mL", "Total Outlet",
            ])
            self.assertTrue(str(summary["C6"].value).startswith("=SUMIFS"))
            self.assertTrue(str(summary["K6"].value).startswith("=COUNTIFS"))
            self.assertIn("$P$2", summary["K6"].value)
            self.assertIn("$Q$2", summary["K6"].value)
            self.assertNotIn("Total", [summary.cell(5, col).value for col in range(1, 12)])
            self.assertNotIn("Actual", [summary.cell(5, col).value for col in range(1, 12)])
            by_date = wb["Summary By Date"]
            self.assertEqual([by_date.cell(6, col).value for col in range(1, 6)], [
                "Region", "Dealer", "Name", "District", "Commune",
            ])
            requested_metrics = [
                "Emergency Outlet", "Attacking Stock Outlet", "Tour Program Outlet",
                "Key Wholesale", "Water", "C-Cola", "Ize PET 300mL", "Ize PET 1500mL",
            ]
            self.assertEqual(by_date["F5"].value, "W1")
            self.assertIn("F5:M5", {str(item) for item in by_date.merged_cells.ranges})
            self.assertEqual(by_date["A4"].value, "WEEKLY PROGRESS")
            self.assertIn("A4:E4", {str(item) for item in by_date.merged_cells.ranges})
            self.assertEqual(
                [by_date.cell(6, col).value for col in range(6, 14)],
                requested_metrics,
            )
            self.assertEqual(by_date["N5"].value, "W2")
            self.assertEqual(
                [by_date.cell(7, col).value for col in range(6, 14)],
                [0] * 8,
            )
            week_3_start = 6 + 2 * 8
            self.assertEqual(
                [by_date.cell(7, col).value for col in range(week_3_start, week_3_start + 8)],
                [2] * 8,
            )
            self.assertEqual(by_date.cell(6, 46).value, "Total Outlet")
            self.assertEqual(by_date.cell(7, 46).value, 2)
            self.assertEqual(by_date.max_column, 46)
            for column in range(6, 46):
                self.assertEqual(by_date.column_dimensions[get_column_letter(column)].width, 7.55)
            self.assertNotIn(
                "Remark Issues", [by_date.cell(6, col).value for col in range(1, 47)]
            )
            self.assertNotIn(
                "Username", [by_date.cell(6, col).value for col in range(1, 258)]
            )
            self.assertEqual(by_date["A7"].value, "R1")
            self.assertEqual(by_date["B7"].value, "CA1")
            self.assertEqual(by_date["C7"].value, "Tester")
            self.assertEqual(by_date["D7"].value, 1)
            self.assertEqual(by_date["E7"].value, 1)
            self.assertEqual(by_date["A8"].value, "TOTAL R1")
            self.assertEqual(by_date["A9"].value, "GRAND TOTAL")
            self.assertEqual(by_date["F4"].value, "=F9")
            self.assertEqual(by_date["N4"].value, "=N9")
            self.assertEqual(by_date.cell(4, 46).value, "=AT9")
            daily = wb["Daily Summary"]
            self.assertEqual([daily.cell(5, col).value for col in range(1, 9)], [
                "Date", "Region", "Dealer", "Telegram Name", "Name", "ID", "District", "Commune",
            ])
            self.assertNotIn("Username", [daily.cell(5, col).value for col in range(1, daily.max_column + 1)])
            self.assertEqual(daily["F6"].value, "99")
            self.assertEqual(daily["G6"].value, 1)
            self.assertEqual(daily["H6"].value, 1)
            self.assertNotIn(
                "Total", [daily.cell(5, col).value for col in range(1, daily.max_column + 1)]
            )
            self.assertIn(
                "Total Outlet", [daily.cell(5, col).value for col in range(1, daily.max_column + 1)]
            )
            wb.close()

    def test_rebuild_from_saved_history_without_rescraping(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "test.db")
            submitted = datetime(2026, 8, 18, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            with db.connect() as con:
                con.execute(
                    """INSERT INTO invalid_reports(
                       group_id,message_id,submitted_at,sender_id,sender_name,sender_username,
                       region,dealer,error_codes,error_message,raw_text)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
                    (-100, 11, submitted.isoformat(), 99, "Tester", "tester",
                     "R1", "CA1", "OLD_FORMAT", "Historical report", FORM),
                )
            result = db.rebuild_outlet_visits("2026-08-01", "2026-08-18")
            self.assertEqual(result["saved"], 1)
            with db.connect() as con:
                row = con.execute(
                    "SELECT emergency_outlet,ize_pet_1500ml FROM outlet_visits"
                ).fetchone()
            self.assertEqual(tuple(row), (1, 1))

    def test_september_summary_by_date_has_five_week_groups(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / "test.db")
            visit = parse_outlet_visit(FORM).visit
            db.save_outlet_visit(
                group_id=-100, message_id=901,
                submitted_at=datetime(2026, 9, 1, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=99, sender_name="Tester", sender_username="tester",
                region="R1", dealer="CA1", visit=visit, raw_text=FORM,
            )
            with db.connect() as con:
                con.execute(
                    "UPDATE outlet_visits SET latitude=11.55,longitude=104.91,"
                    "gps_status='GPS_MATCHED' WHERE group_id=-100 AND message_id=901"
                )

            output = export_outlet_visit(
                db, root / "Outlet Visit in Sep'26.xlsx", "2026-09-01", "2026-09-01"
            )
            workbook = load_workbook(output, data_only=False)
            sheet = workbook["Summary By Date"]
            first_metric_col = 6
            week_5_col = first_metric_col + 4 * 8
            total_outlet_col = first_metric_col + 5 * 8
            self.assertEqual(sheet.max_column, 46)
            self.assertEqual(sheet.cell(5, week_5_col).value, "W5")
            self.assertIn(
                f"{get_column_letter(week_5_col)}5:{get_column_letter(week_5_col + 7)}5",
                {str(item) for item in sheet.merged_cells.ranges},
            )
            self.assertEqual(sheet.cell(6, total_outlet_col).value, "Total Outlet")
            self.assertNotIn(
                "Remark Issues",
                [sheet.cell(6, col).value for col in range(1, sheet.max_column + 1)],
            )
            self.assertEqual(sheet["A4"].value, "WEEKLY PROGRESS")
            self.assertEqual(sheet["A2"].value, "Summary By Date — September 2026")
            workbook.close()

    def test_daily_summary_counts_two_pins_in_one_commune_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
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
            visit = parse_outlet_visit(FORM).visit
            for message_id, latitude, longitude in (
                (21, 13.55, 102.95), (22, 13.65, 103.05),
            ):
                db.save_outlet_visit(
                    group_id=-100, message_id=message_id,
                    submitted_at=datetime(2026, 8, 25, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                    sender_id=636032685, sender_name="Cheat Un",
                    sender_username="Cheatun_SS", region="R1", dealer="CA1",
                    visit=visit, raw_text=FORM,
                )
                with db.connect() as con:
                    con.execute(
                        "UPDATE outlet_visits SET latitude=?,longitude=?,gps_status='GPS_MATCHED' "
                        "WHERE group_id=-100 AND message_id=?",
                        (latitude, longitude, message_id),
                    )
            project = Path(__file__).resolve().parents[1]
            output = export_outlet_visit(
                db, root / "outlet.xlsx", "2026-08-25", "2026-08-25",
                project / "templates" / "R1-R8-Master List.xlsx",
            )
            workbook = load_workbook(output, data_only=False)
            daily = workbook["Daily Summary"]
            self.assertEqual(daily["D6"].value, "Cheat Un")
            self.assertEqual(daily["E6"].value, "UN Cheat")
            self.assertEqual(daily["F6"].value, "636032685")
            self.assertEqual(daily["G6"].value, 1)
            self.assertEqual(daily["H6"].value, 1)
            self.assertEqual(daily["Q6"].value, 2)
            by_date = workbook["Summary By Date"]
            self.assertEqual(by_date["C7"].value, "UN Cheat")
            self.assertEqual(by_date["D7"].value, 1)
            self.assertEqual(by_date["E7"].value, 1)
            self.assertEqual(by_date.cell(7, by_date.max_column).value, 2)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
