import json
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook

from banner_tracker.combined_summary_exporter import export_combined_summary
from banner_tracker.database import Database
from banner_tracker.outlet_visit import parse_outlet_visit
from banner_tracker.parser import BannerNormalizer, parse_form


REPORT = """Dealer: KTB1
Outlet Name: Test Shop
Phone: 012345678
Outlet Type: DS
Banner Type: Dazz 1, Exprez 1
Emergency Outlet: 1
Attacking Stock: 2
Tour Program: 0
Key Wholesale: 1
Water: 3
C-Cola: 1
Ize PET 300mL: 2
Ize PET 1500mL: 0
* ProductDisplay: YES
*Remark Issues:
"""


class RecoveryAndCombinedTests(unittest.TestCase):
    def test_combined_reads_three_workbooks_and_adds_region_and_grand_totals(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            banner_path = root / "banner.xlsx"
            outlet_path = root / "outlet.xlsx"
            product_path = root / "product.xlsx"

            banner = Workbook()
            ws = banner.active
            ws.title = "Deployed_Telegram"
            banner_headers = [
                "Region", "Dealer", "Message date", "Sender", "CBC", "CB 4.4",
                "CB Black", "CB Lite", "C-Cola", "C-ED", "C-Sport", "CB Wedding",
                "Dazz", "DAZZ ZERO", "Exprez", "Wurkz Ice", "Wurkz", "Water", "IZE",
            ]
            ws.append(banner_headers)
            # Historical Banner source rows must be included in Combined; the
            # Telegram continuation date (19-Aug) is not a reporting cutoff.
            ws.append(["R2", "KTB1", datetime(2026, 8, 3), "Test User", *([0] * 8), 2, *([0] * 6)])
            ws.append(["R2", "KTB1", datetime(2026, 8, 3), "@Pheak_GPS", *([0] * 8), 9, *([0] * 6)])
            banner.save(banner_path)

            outlet = Workbook()
            ws = outlet.active
            ws.title = "Outlet_Visit"
            ws.append(["Date", "Region", "Dealer", "Telegram Name", *[label for label, _ in [
                ("Emergency Outlet", ""), ("Attacking Stock", ""), ("Tour Program", ""),
                ("Key Wholesale", ""), ("Water", ""), ("C-Cola", ""),
                ("Ize PET 300mL", ""), ("Ize PET 1500mL", ""),
            ]]])
            ws.append([datetime(2026, 8, 18), "R2", "KTB1", "Test User", 3, 0, 0, 0, 0, 0, 0, 0])
            outlet.save(outlet_path)

            product = Workbook()
            ws = product.active
            ws.title = "Detail"
            ws.append(["Date", "Region", "Dealer", "Telegram Name", "Product Display"])
            ws.append([datetime(2026, 8, 1), "R2", "KTB1", "Test User", 1])
            product.save(product_path)

            output = root / "combined.xlsx"
            export_combined_summary(
                Database(root / "unused.db"), output, "2026-08-01", "2026-08-20",
                banner_start_date="2026-08-01", outlet_start_date="2026-08-18",
                product_start_date="2026-08-01", banner_workbook=banner_path,
                outlet_workbook=outlet_path, product_workbook=product_path,
            )
            workbook = load_workbook(output, data_only=True)
            ws = workbook["Combined Summary"]
            headers = {ws.cell(6, col).value: col for col in range(1, ws.max_column + 1)}
            detail_by_date = {
                ws.cell(row, 1).value.date(): row
                for row in range(7, ws.max_row + 1)
                if isinstance(ws.cell(row, 1).value, datetime)
                and ws.cell(row, 4).value == "Test User"
            }
            product_row = detail_by_date[datetime(2026, 8, 1).date()]
            banner_row = detail_by_date[datetime(2026, 8, 3).date()]
            outlet_row = detail_by_date[datetime(2026, 8, 18).date()]
            self.assertEqual(ws.cell(product_row + 1, 1).value, "TOTAL R2")
            self.assertEqual(ws.cell(product_row + 1, headers["Product Display"]).value, 1)
            self.assertEqual(ws.cell(banner_row + 1, 1).value, "TOTAL R2")
            self.assertEqual(ws.cell(banner_row + 1, headers["Dazz"]).value, 11)
            self.assertEqual(ws.cell(outlet_row + 1, 1).value, "TOTAL R2")
            self.assertEqual(ws.cell(outlet_row + 1, headers["Emergency Outlet"]).value, 3)
            grand_row = next(
                row for row in range(7, ws.max_row + 1)
                if ws.cell(row, 1).value == "GRAND TOTAL"
            )
            self.assertEqual(ws.cell(grand_row, headers["Dazz"]).value, 11)
            exported_names = {ws.cell(row, 4).value for row in range(7, ws.max_row + 1)}
            self.assertIn("@Pheak_GPS", exported_names)
            workbook.close()

    def test_saved_outlet_message_recovers_banner_and_product_without_rescrape(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            aliases = root / "aliases.json"
            aliases.write_text(json.dumps({
                "Dazz": ["Dazz"], "Exprez": ["Exprez", "Express"]
            }), encoding="utf-8")
            db = Database(root / "test.db")
            parsed = parse_outlet_visit(REPORT)
            self.assertTrue(parsed.is_candidate)
            db.save_outlet_visit(
                group_id=100, message_id=200, submitted_at=datetime(2026, 8, 20, 9, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=300, sender_name="Test User", sender_username="tester",
                region="R2", dealer="KTB1", visit=parsed.visit, raw_text=REPORT,
            )
            result = db.recover_forms_from_saved_sources(
                BannerNormalizer(aliases), "2026-08-20", "2026-08-20"
            )
            self.assertEqual(result["forms_recovered"], 1)
            with db.connect() as con:
                form = con.execute("SELECT * FROM banner_forms").fetchone()
                details = con.execute(
                    "SELECT banner_name,quantity FROM banner_details ORDER BY banner_name"
                ).fetchall()
            self.assertEqual(form["product_display"], "Yes")
            self.assertEqual([(r[0], r[1]) for r in details], [("Dazz", 1), ("Exprez", 1)])

            output = root / "combined.xlsx"
            export_combined_summary(db, output, "2026-08-20", "2026-08-20")
            wb = load_workbook(output, data_only=True)
            ws = wb["Combined Summary"]
            headers = [ws.cell(6, col).value for col in range(1, ws.max_column + 1)]
            self.assertEqual(headers[:6], [
                "Date", "Region", "Dealer", "Telegram Name", "Username", "Telegram ID"
            ])
            self.assertEqual(headers[-1], "Product Display")
            self.assertEqual(ws.cell(7, headers.index("Dazz") + 1).value, 1)
            self.assertEqual(ws.cell(7, headers.index("Exprez") + 1).value, 1)
            self.assertEqual(ws.cell(7, headers.index("Product Display") + 1).value, 1)
            wb.close()

    def test_combined_summary_keeps_product_display_independent_from_outlet_rows(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            aliases = root / "aliases.json"
            aliases.write_text(json.dumps({
                "Dazz": ["Dazz"], "Exprez": ["Exprez"]
            }), encoding="utf-8")
            normalizer = BannerNormalizer(aliases)
            db = Database(root / "test.db")
            form = parse_form(REPORT)
            self.assertIsNotNone(form)
            items = normalizer.parse(form.banner_text)
            visit = parse_outlet_visit(REPORT).visit
            self.assertIsNotNone(visit)
            zone = ZoneInfo("Asia/Phnom_Penh")

            def save_form(day: int, message_id: int, sender_name: str = "Test User"):
                db.save_form(
                    group_id=100, message_id=message_id,
                    submitted_at=datetime(2026, 8, day, 9, tzinfo=zone),
                    sender_id=300 if sender_name == "Test User" else 999,
                    sender_name=sender_name, sender_username="tester",
                    region="R2", dealer="KTB1", form=form, items=list(items), raw_text=REPORT,
                )

            def save_visit(day: int, message_id: int):
                db.save_outlet_visit(
                    group_id=100, message_id=message_id,
                    submitted_at=datetime(2026, 8, day, 10, tzinfo=zone),
                    sender_id=300, sender_name="Test User", sender_username="tester",
                    region="R2", dealer="KTB1", visit=visit, raw_text=REPORT,
                )

            save_form(1, 1)      # Banner + Product historical source.
            save_visit(17, 17)   # Ignored before the Outlet Visit start date.
            save_visit(18, 18)   # Outlet only; never a Product Display source.
            save_form(18, 118)   # Banner + Product.
            save_form(19, 19)    # Banner + Product.
            # Combined does not apply a second sender filter. It reproduces the
            # approved source workbook/database rows exactly.
            save_form(19, 919, "Sovannvong LOEM")

            output = root / "combined.xlsx"
            export_combined_summary(
                db, output, "2026-08-01", "2026-08-20",
                banner_start_date="2026-08-01",
                outlet_start_date="2026-08-18",
                product_start_date="2026-08-01",
            )
            wb = load_workbook(output, data_only=True)
            ws = wb["Combined Summary"]
            headers = {ws.cell(6, col).value: col for col in range(1, ws.max_column + 1)}
            rows = {
                ws.cell(row, 1).value.day: row
                for row in range(7, ws.max_row + 1)
                if ws.cell(row, 4).value == "Test User"
            }
            self.assertEqual(ws.cell(rows[1], headers["Product Display"]).value, 1)
            self.assertEqual(ws.cell(rows[1], headers["Dazz"]).value, 1)
            self.assertEqual(ws.cell(rows[1], headers["Exprez"]).value, 1)
            self.assertNotIn(17, rows)
            self.assertEqual(ws.cell(rows[18], headers["Emergency Outlet"]).value, 1)
            self.assertEqual(ws.cell(rows[18], headers["Dazz"]).value, 1)
            self.assertEqual(ws.cell(rows[18], headers["Exprez"]).value, 1)
            self.assertEqual(ws.cell(rows[18], headers["Product Display"]).value, 1)
            self.assertEqual(ws.cell(rows[19], headers["Dazz"]).value, 1)
            self.assertEqual(ws.cell(rows[19], headers["Exprez"]).value, 1)
            self.assertEqual(ws.cell(rows[19], headers["Product Display"]).value, 1)
            exported_names = {
                ws.cell(row, 4).value for row in range(7, ws.max_row + 1)
            }
            self.assertIn("Sovannvong LOEM", exported_names)
            wb.close()


if __name__ == "__main__":
    unittest.main()
