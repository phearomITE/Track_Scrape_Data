from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook

from banner_tracker.market_activities import (
    MARKET_HEADERS, MarketActivityRecord, export_market_activities, pair_market_locations,
    parse_market_activity,
)


CA3 = """Dealer: CA3
+ Outlet name:បង រិទ្ធ
+ Phone: 086359466
+ Outlet type: DS
+Product Display:
+ Issue:
FIX ISSUE :"""

KPT2 = """Dealer: KPT2
+ Outlet na : គីមស៊ាន
+Product Display: no
+issuse: no ize 1.5l . Ize 300ml"""

SMR5 = """Dealer:SMR5
+ Outlet Name យន ឡាវ
+ Outlet typ RT
+Product Display: No
+ Issue: No Dazz Zero,Exprez Melon,Wurkz Ice."""


class MarketActivitiesTests(unittest.TestCase):
    def test_market_activity_parser_supports_uploaded_variants(self):
        ca3 = parse_market_activity(CA3)
        kpt2 = parse_market_activity(KPT2)
        smr5 = parse_market_activity(SMR5)
        self.assertEqual((ca3.region, ca3.dealer, ca3.products_display), ("R1", "CA3", ""))
        self.assertEqual((kpt2.region, kpt2.dealer, kpt2.products_display), ("R3", "KPT2", "No"))
        self.assertEqual((smr5.region, smr5.dealer, smr5.products_display), ("R8", "SMR5", "No"))
        self.assertEqual(ca3.outlet_name, "បង រិទ្ធ")
        self.assertEqual(MARKET_HEADERS, [
            "N.", "Sender_Name", "Timestamp", "Text", "Dealer", "Outlet Name",
            "Latitude", "Longitude", "Product Display",
        ])

    def test_market_activity_requires_valid_dealer_and_outlet(self):
        self.assertIsNone(parse_market_activity("Dealer: CA3\nProduct Display: yes"))
        self.assertIsNone(parse_market_activity("Dealer: UNKNOWN\nOutlet name: Test"))

    def test_market_location_pairing_prefers_direct_reply(self):
        now = datetime(2026, 9, 3, 3, tzinfo=timezone.utc)
        record = MarketActivityRecord(10, now, 100, "Cheat Un", "CA3", "R1", "បង រិទ្ធ", "Yes", CA3)
        locations = [{
            "message_id": 11, "sent_at": now, "sender_id": 200,
            "reply_to_message_id": 10, "latitude": 11.5, "longitude": 104.9,
        }]
        pair_market_locations([record], locations)
        self.assertEqual((record.latitude, record.longitude), (11.5, 104.9))

    def test_market_export_matches_supplied_column_layout(self):
        now = datetime(2026, 9, 2, 7, 52, tzinfo=timezone.utc)
        record = MarketActivityRecord(
            10, now, 100, "Cheat Un", "CA1", "R1", "Outlet A", "Yes", CA3,
            11.659121, 104.701420,
        )
        with TemporaryDirectory() as directory:
            output = export_market_activities([record], Path(directory) / "market.xlsx")
            workbook = load_workbook(output, data_only=False)
            sheet = workbook["Market Activities"]
            self.assertEqual([cell.value for cell in sheet[1]], MARKET_HEADERS)
            self.assertEqual(sheet["A2"].value, 1)
            self.assertEqual(sheet["B2"].value, "Cheat Un")
            self.assertEqual(sheet["E2"].value, "CA1")
            self.assertEqual(sheet["F2"].value, "Outlet A")
            self.assertEqual(sheet["I2"].value, "Yes")
            self.assertEqual(sheet.auto_filter.ref, "A1:I2")
            workbook.close()
