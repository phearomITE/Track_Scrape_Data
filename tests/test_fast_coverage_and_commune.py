import json
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from banner_tracker.commune import CommuneResolver, commune_identity
from banner_tracker.database import Database
from banner_tracker.parser import ParsedForm
from banner_tracker.product_display_exporter import export_product_display
from banner_tracker.telegram_identity import stable_telegram_id


def product_form(outlet: str) -> ParsedForm:
    return ParsedForm(
        dealer="CA1", outlet_name=outlet, phone="0123", outlet_type="WS",
        banner_text="", product_display="Yes", remark_issues="",
    )


def simple_geojson(path: Path) -> None:
    payload = {
        "type": "FeatureCollection",
        "features": [{
            "type": "Feature",
            "properties": {
                "ADM3_PCODE": "KH010201", "ADM3_EN": "Banteay Neang",
                "ADM2_EN": "Mongkol Borei", "ADM1_EN": "Banteay Meanchey",
            },
            "geometry": {
                "type": "Polygon",
                "coordinates": [[
                    [102.9, 13.5], [103.1, 13.5], [103.1, 13.7],
                    [102.9, 13.7], [102.9, 13.5],
                ]],
            },
        }],
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload), encoding="utf-8")


class FastCoverageAndCommuneTests(unittest.TestCase):
    def test_kml_resolves_commune_and_local_district_name(self):
        with tempfile.TemporaryDirectory() as tmp:
            kml = Path(tmp) / "Map_KML.kml"
            kml.write_text("""<?xml version="1.0" encoding="utf-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2"><Document><Placemark>
<ExtendedData><SchemaData>
<SimpleData name="HRName">Chaom Chau 1</SimpleData>
<SimpleData name="COM_CODE">120914</SimpleData>
<SimpleData name="DIS_CODE">1209</SimpleData>
<SimpleData name="PRO_CODE">12</SimpleData>
<SimpleData name="0001- DEAL">សង្កាត់ចោមចៅទី១ [ខណ្ឌពោធិ៍សែនជ័យ]</SimpleData>
</SchemaData></ExtendedData>
<Polygon><outerBoundaryIs><LinearRing><coordinates>
104.8,11.5 104.9,11.5 104.9,11.6 104.8,11.6 104.8,11.5
</coordinates></LinearRing></outerBoundaryIs></Polygon>
</Placemark></Document></kml>""", encoding="utf-8")
            resolved = CommuneResolver(kml).resolve(11.55, 104.85)
            self.assertIsNotNone(resolved)
            self.assertEqual(resolved.code, "120914")
            self.assertEqual(resolved.name, "Chaom Chau 1")
            self.assertEqual(resolved.district, "ខណ្ឌពោធិ៍សែនជ័យ")

    def test_exact_coverage_returns_only_the_unchecked_tail_day(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / "data" / "tracker.db")
            db.upsert_group(900, "R1-CA1 Execution Excellent", "R1", "CA1", "EXECUTION")
            start = datetime(2026, 8, 20, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            stop = datetime(2026, 8, 25, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            db.mark_track_range_complete("PRODUCT_DISPLAY", 900, start, stop)
            self.assertEqual(
                db.missing_track_ranges("PRODUCT_DISPLAY", "2026-08-20", "2026-08-25"),
                [("2026-08-25", "2026-08-25")],
            )

    def test_a_saved_row_without_coverage_does_not_hide_an_incomplete_day(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / "data" / "tracker.db")
            db.upsert_group(900, "R1-CA1 Execution Excellent", "R1", "CA1", "EXECUTION")
            db.save_form(
                group_id=900, message_id=1,
                submitted_at=datetime(2026, 8, 24, 10, tzinfo=ZoneInfo("Asia/Phnom_Penh")),
                sender_id=1, sender_name="Tester", sender_username="tester",
                region="R1", dealer="CA1", form=product_form("Saved"), items=[],
                raw_text="Dealer: CA1\n* Product Display : Yes",
            )
            self.assertEqual(
                db.missing_track_ranges("PRODUCT_DISPLAY", "2026-08-24", "2026-08-24"),
                [("2026-08-24", "2026-08-24")],
            )

    def test_field_presence_upgrade_resets_only_product_display_coverage_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "data" / "tracker.db"
            db = Database(path)
            db.upsert_group(1, "R1-CA1 Execution Excellent", "R1", "CA1")
            start = datetime(2026, 8, 25, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            stop = datetime(2026, 8, 26, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            db.mark_track_range_complete("BANNER", 1, start, stop)
            db.mark_track_range_complete("PRODUCT_DISPLAY", 1, start, stop)
            db.save_sync_checkpoint(
                group_id=1, last_message_id=9717,
                last_message_date=start, history_from=start,
                history_to=stop, history_complete=True,
            )
            # Simulate a database created by the previous Yes-only parser.
            with db.connect() as con:
                con.execute(
                    "DELETE FROM app_state "
                    "WHERE key='product_display_execution_media_rescan_v3'"
                )

            upgraded = Database(path)
            self.assertEqual(
                upgraded.missing_track_ranges(
                    "PRODUCT_DISPLAY", "2026-08-25", "2026-08-25"
                ),
                [("2026-08-25", "2026-08-25")],
            )
            self.assertEqual(
                upgraded.missing_track_ranges("BANNER", "2026-08-25", "2026-08-25"),
                [],
            )
            self.assertEqual(upgraded.sync_checkpoint(1)["history_complete"], 1)
            # The migration is one-time. New fixed-parser coverage is retained.
            upgraded.mark_track_range_complete("PRODUCT_DISPLAY", 1, start, stop)
            reopened = Database(path)
            self.assertEqual(
                reopened.missing_track_ranges(
                    "PRODUCT_DISPLAY", "2026-08-25", "2026-08-25"
                ),
                [],
            )

    def test_successful_empty_day_is_complete_for_every_group(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / "data" / "tracker.db")
            db.upsert_group(1, "R1-CA1 Execution Excellent", "R1", "CA1")
            db.upsert_group(2, "R1-CA2 Execution Excellent", "R1", "CA2")
            start = datetime(2026, 8, 25, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            stop = datetime(2026, 8, 26, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            db.mark_track_range_complete("OUTLET_VISIT", 1, start, stop)
            db.mark_track_range_complete("OUTLET_VISIT", 2, start, stop)
            self.assertEqual(
                db.missing_track_ranges("OUTLET_VISIT", "2026-08-25", "2026-08-25"), []
            )

    def test_privacy_fallback_is_upgraded_to_real_cheat_un_id(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / "data" / "tracker.db")
            db.upsert_group(1, "R1-CA1 Execution Excellent", "R1", "CA1")
            db.upsert_group(900, "Display Product", "PD", "DISPLAY", "PRODUCT_DISPLAY")
            submitted = datetime(2026, 8, 24, 10, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            db.save_form(
                group_id=1, message_id=1, submitted_at=submitted,
                sender_id=636032685, sender_name="Cheat Un", sender_username="Cheatun_SS",
                region="R1", dealer="CA1", form=product_form("Execution"), items=[],
                raw_text="Dealer: CA1\n* Product Display : Yes",
            )
            fallback = stable_telegram_id(None, "Cheat Un", "")
            db.save_form(
                group_id=900, message_id=2, submitted_at=submitted,
                sender_id=fallback, sender_name="Cheat Un", sender_username="",
                region="R1", dealer="CA1", form=product_form("Forward"), items=[],
                raw_text="Dealer: CA1\n* Product Display : Yes",
            )
            db.ensure_telegram_ids()
            with db.connect() as con:
                row = con.execute(
                    "SELECT sender_id,sender_name,sender_username FROM banner_forms "
                    "WHERE group_id=900 AND message_id=2"
                ).fetchone()
            self.assertEqual(row["sender_id"], 636032685)
            self.assertEqual(row["sender_name"], "Cheat Un")
            self.assertEqual(row["sender_username"], "Cheatun_SS")

    def test_two_pins_in_banteay_neang_count_as_one_commune(self):
        with tempfile.TemporaryDirectory() as tmp:
            geojson = Path(tmp) / "reference" / "CambodiaCommuneBoundaries.geojson"
            simple_geojson(geojson)
            resolver = CommuneResolver(geojson)
            first = resolver.resolve(13.55, 102.95)
            second = resolver.resolve(13.65, 103.05)
            self.assertEqual(first.name, "Banteay Neang")
            self.assertEqual(commune_identity(first), commune_identity(second))
            self.assertEqual(len({commune_identity(first), commune_identity(second)}), 1)

    def test_product_performance_uses_canonical_name_and_unique_commune(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            simple_geojson(root / "reference" / "CambodiaCommuneBoundaries.geojson")
            db = Database(root / "data" / "tracker.db")
            db.upsert_group(900, "R1-CA1 Execution Excellent", "R1", "CA1", "EXECUTION")
            submitted = datetime(2026, 8, 25, 10, tzinfo=ZoneInfo("Asia/Phnom_Penh"))
            for message_id, outlet, lat, lon in (
                (1, "First", 13.55, 102.95), (2, "Second", 13.65, 103.05),
            ):
                db.save_form(
                    group_id=900, message_id=message_id, submitted_at=submitted,
                    sender_id=636032685, sender_name="Cheat Un", sender_username="Cheatun_SS",
                    region="R1", dealer="CA1", form=product_form(outlet), items=[],
                    raw_text="Dealer: CA1\n* Product Display : Yes",
                )
                db.save_location(
                    group_id=900, message_id=100 + message_id, sent_at=submitted,
                    sender_id=636032685, latitude=lat, longitude=lon,
                    reply_to_message_id=message_id, window_minutes=60,
                )
            output = root / "exports" / "Product Display in Aug'26.xlsx"
            export_product_display(db, root / "unused.xlsx", output, "2026-08-25", "2026-08-25")
            workbook = load_workbook(output, read_only=True, data_only=False)
            performance = workbook["Performance"]
            self.assertEqual(
                [performance.cell(5, col).value for col in range(1, 7)],
                ["Region", "Dealer", "Telegram Name", "Name", "ID", "Commune"],
            )
            self.assertEqual(performance.cell(6, 3).value, "Cheat Un")
            self.assertEqual(performance.cell(6, 4).value, "UN Cheat")
            self.assertEqual(str(performance.cell(6, 5).value), "636032685")
            self.assertEqual(performance.cell(6, 6).value, 1)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
