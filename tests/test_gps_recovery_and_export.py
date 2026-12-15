import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.parser import BannerItem, ParsedForm


class GpsRecoveryAndExportTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.db = Database(self.root / "test.db")
        self.sent = datetime(2026, 8, 18, 8, tzinfo=ZoneInfo("Asia/Phnom_Penh"))

    def tearDown(self):
        self.temp.cleanup()

    def save_form(self, group_id, message_id, sender_id, sent_at):
        self.db.save_form(
            group_id=group_id, message_id=message_id, submitted_at=sent_at,
            sender_id=sender_id, sender_name="Tester", sender_username="tester",
            region="R1", dealer="CA1",
            form=ParsedForm("CA1", "Outlet", "", "DS", "Dazz 1", "", ""),
            items=[BannerItem("Dazz", 1, "Dazz 1")],
            raw_text="Dealer: CA1\nOutlet Name: Outlet\nOutlet Type: DS\nBanner Type: Dazz 1",
        )

    def test_recover_direct_reply_and_same_sender(self):
        # Location can arrive before the form in a historical import.
        self.db.save_location(
            group_id=-100, message_id=201, sent_at=self.sent + timedelta(minutes=2),
            sender_id=999, latitude=11.55, longitude=104.91,
            reply_to_message_id=101, window_minutes=10,
        )
        self.save_form(-100, 101, 10, self.sent)

        self.db.save_location(
            group_id=-101, message_id=202, sent_at=self.sent + timedelta(minutes=35),
            sender_id=20, latitude=12.55, longitude=105.91,
            reply_to_message_id=None, window_minutes=10,
        )
        self.save_form(-101, 102, 20, self.sent)

        result = self.db.rebuild_gps_links("2026-08-18", "2026-08-18", 60)
        self.assertEqual(result["direct_reply"], 1)
        self.assertEqual(result["same_sender"], 1)
        self.assertEqual(result["still_missing"], 0)

    def test_banner_mapping_unique_nearby_pin_matches_different_forwarded_sender(self):
        self.save_form(-200, 93186, 111, self.sent)
        matched = self.db.save_location(
            group_id=-200, message_id=93187,
            sent_at=self.sent + timedelta(minutes=1), sender_id=222,
            latitude=12.011020, longitude=105.488661,
            reply_to_message_id=90000, window_minutes=60,
            allow_unique_nearby=True,
        )
        self.assertEqual(matched, 93186)
        with self.db.connect() as connection:
            row = connection.execute(
                "SELECT latitude,longitude,gps_status FROM banner_forms WHERE group_id=-200 AND message_id=93186"
            ).fetchone()
        self.assertEqual((row["latitude"], row["longitude"]), (12.011020, 105.488661))
        self.assertEqual(row["gps_status"], "GPS_MATCHED")

    def test_execution_unique_nearby_pin_can_match_different_sender(self):
        self.save_form(-300, 100733, 111, self.sent)
        matched = self.db.save_location(
            group_id=-300, message_id=100734,
            sent_at=self.sent + timedelta(minutes=1), sender_id=222,
            latitude=13.12345, longitude=106.54321,
            reply_to_message_id=None, window_minutes=10,
            allow_unique_nearby=True,
        )
        self.assertEqual(matched, 100733)
        with self.db.connect() as connection:
            row = connection.execute(
                "SELECT latitude,longitude,gps_status FROM banner_forms "
                "WHERE group_id=-300 AND message_id=100733"
            ).fetchone()
        self.assertAlmostEqual(row["latitude"], 13.12345)
        self.assertAlmostEqual(row["longitude"], 106.54321)
        self.assertEqual(row["gps_status"], "GPS_MATCHED")

    def test_rebuild_recovers_existing_unmatched_unique_nearby_pin(self):
        self.save_form(-400, 272600, 111, self.sent)
        self.db.save_location(
            group_id=-400, message_id=272601,
            sent_at=self.sent + timedelta(minutes=1), sender_id=222,
            latitude=13.81982, longitude=106.9704866,
            reply_to_message_id=272599, window_minutes=10,
            allow_unique_nearby=False,
        )
        result = self.db.rebuild_gps_links("2026-08-18", "2026-08-18", 60)
        self.assertEqual(result["unique_nearby"], 1)
        self.assertEqual(result["still_missing"], 0)
        with self.db.connect() as connection:
            row = connection.execute(
                "SELECT latitude,longitude,gps_status FROM banner_forms "
                "WHERE group_id=-400 AND message_id=272600"
            ).fetchone()
        self.assertEqual((row["latitude"], row["longitude"]), (13.81982, 106.9704866))
        self.assertEqual(row["gps_status"], "GPS_MATCHED_UNIQUE_NEARBY")

    def test_rebuild_recovers_same_sender_map_immediately_before_form(self):
        self.db.save_location(
            group_id=-401, message_id=246745,
            sent_at=self.sent, sender_id=477167813,
            latitude=11.3882961, longitude=104.4820856,
            reply_to_message_id=None, window_minutes=10,
            allow_unique_nearby=False,
        )
        self.save_form(
            -401, 246746, 477167813,
            self.sent + timedelta(seconds=9),
        )
        result = self.db.rebuild_gps_links("2026-08-18", "2026-08-18", 60)
        self.assertEqual(result["reverse_same_sender"], 1)
        with self.db.connect() as connection:
            row = connection.execute(
                "SELECT latitude,longitude,gps_status FROM banner_forms "
                "WHERE group_id=-401 AND message_id=246746"
            ).fetchone()
        self.assertEqual((row["latitude"], row["longitude"]), (11.3882961, 104.4820856))
        self.assertEqual(row["gps_status"], "GPS_MATCHED_REVERSE_SAME_SENDER")

    def test_banner_mapping_busy_stream_matches_map_before_next_form(self):
        self.db.upsert_group(-500, "Banner Mapping", "", "", "BANNER_MAPPING")
        self.save_form(-500, 94477, 111, self.sent)
        self.save_form(-500, 94482, 222, self.sent + timedelta(seconds=3))
        # Different outer sender and no usable reply relation.
        self.db.save_location(
            group_id=-500, message_id=94481,
            sent_at=self.sent + timedelta(seconds=2), sender_id=999,
            latitude=13.5931279, longitude=103.1692436,
            reply_to_message_id=None, window_minutes=10,
            allow_unique_nearby=False,
        )
        self.db.save_location(
            group_id=-500, message_id=94486,
            sent_at=self.sent + timedelta(seconds=5), sender_id=999,
            latitude=13.593045, longitude=103.168921,
            reply_to_message_id=None, window_minutes=10,
            allow_unique_nearby=False,
        )
        result = self.db.rebuild_gps_links("2026-08-18", "2026-08-18", 60)
        self.assertEqual(result["mapping_sequence"], 2)
        with self.db.connect() as connection:
            rows = connection.execute(
                "SELECT message_id,latitude,longitude,gps_status FROM banner_forms "
                "WHERE group_id=-500 ORDER BY message_id"
            ).fetchall()
        self.assertEqual(rows[0]["latitude"], 13.5931279)
        self.assertEqual(rows[1]["latitude"], 13.593045)
        self.assertTrue(all(row["gps_status"] == "GPS_MATCHED_MAPPING_SEQUENCE" for row in rows))

    def test_raw_and_detail_have_no_blank_coordinates(self):
        self.save_form(-100, 101, 10, self.sent)
        self.save_form(-100, 102, 11, self.sent + timedelta(minutes=1))
        with self.db.connect() as con:
            con.execute(
                """UPDATE banner_forms SET latitude=11.55,longitude=104.91,
                   gps_status='GPS_MATCHED' WHERE group_id=-100 AND message_id=101"""
            )
        output = export_excel(
            self.db, self.root / "unused.xlsx", self.root / "output.xlsx",
            "2026-08-18", "2026-08-18",
        )
        wb = load_workbook(output, data_only=True, read_only=True)
        for sheet, lat_header, lon_header in [("Raw", "Lat", "Lon"), ("Detail", "Lat", "Lon")]:
            ws = wb[sheet]
            headers = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
            lat_i, lon_i = headers.index(lat_header), headers.index(lon_header)
            for row in ws.iter_rows(min_row=2, values_only=True):
                self.assertIsNotNone(row[lat_i])
                self.assertIsNotNone(row[lon_i])
        self.assertEqual(wb["GPS Missing"].max_row, 2)
        deployed = wb["Deployed_Telegram"]
        headers = list(next(deployed.iter_rows(min_row=1, max_row=1, values_only=True)))
        self.assertEqual(headers, [
            "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone", "Banner",
            "POSM", "PROGRAM", "Latitude", "Longitude", "Has", "Message date",
            "Message ID", "Sender", "Raw",
        ])
        self.assertEqual(deployed.max_row, 2)
        self.assertEqual(deployed["A2"].value, 1)
        self.assertEqual(deployed["J2"].value, 11.55)
        self.assertEqual(deployed["K2"].value, 104.91)
        self.assertEqual(deployed["L2"].value, "Yes")
        wb.close()

    def test_product_display_recovery_preserves_shared_execution_gps(self):
        group_id = -1004392062380
        self.db.upsert_group(group_id, "R4-KTL6 Execution Excellent", "R4", "KTL6")
        base = datetime(2026, 8, 21, 7, 45, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
        for mid in (1584,1591):
            self.db.save_form(
                group_id=group_id, message_id=mid, submitted_at=base,
                sender_id=410896523, sender_name="Original Sender", sender_username="",
                region="R4", dealer="KTL6",
                form=ParsedForm("KTL6", str(mid), "0965443053", "DS", "", "Yes", ""),
                items=[], raw_text="Dealer: KTL6\n* Product Display: Yes",
            )
        with self.db.connect() as con:
            con.execute("UPDATE banner_forms SET latitude=11.82,longitude=104.62,gps_status='GPS_MATCHED' WHERE message_id=1584")
            con.execute(
                """INSERT INTO locations(group_id,message_id,sent_at,sender_id,latitude,longitude,reply_to_message_id)
                   VALUES(?,?,?,?,?,?,?)""",
                (group_id,1595,base.isoformat(),410896523,11.83,104.63,1591),
            )
        result=self.db.rebuild_product_display_gps_links("2026-08-21","2026-08-21")
        self.assertEqual(result["direct_reply"],1)
        self.assertEqual(result["still_missing"],0)
        with self.db.connect() as con:
            values=[tuple(row) for row in con.execute("SELECT latitude,longitude FROM banner_forms ORDER BY message_id")]
        self.assertEqual(values,[(11.82,104.62),(11.83,104.63)])


if __name__ == "__main__":
    unittest.main()
