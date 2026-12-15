import unittest
import tempfile
from datetime import datetime, timezone
from pathlib import Path

from banner_tracker.parser import (
    BannerNormalizer,
    extract_banner_text,
    has_banner_label,
    has_meaningful_banner_text,
    parse_form,
    validate_report,
)
from banner_tracker.database import Database


ROOT = Path(__file__).resolve().parents[1]


class BannerFieldReferenceTests(unittest.TestCase):
    def test_case_spacing_and_close_spelling_variants(self):
        variants = {
            "Banner Type: Dazz 1": "Dazz 1",
            "banner type: CBL 1": "CBL 1",
            "Banner type: Exprez 1": "Exprez 1",
            "banner Type: Wurkz 1": "Wurkz 1",
            "BANNER TYPE = IZE 1": "IZE 1",
            "Banner Ty: CB 4.4 1": "CB 4.4 1",
            "Bunner: Water 1": "Water 1",
            "Baner Type: CBB 1": "CBB 1",
            "Bannner Tpye - Dazz 1": "Dazz 1",
            "Banner Dazz 1": "Dazz 1",
            "* Banner-Type : CBC 1": "CBC 1",
            "Banner Type:\u00a0\u200b Dazz1": "Dazz1",
            "banner type: water 1m, Exprez 1m, Sport 1m": "water 1m, Exprez 1m, Sport 1m",
            "BANNER TYPE: water 1m, Exprez 1m, Sport 1m": "water 1m, Exprez 1m, Sport 1m",
            "BaNnEr TyPe: water 1m": "water 1m",
            "BannerType: water 1m": "water 1m",
            "bannerType: water 1m": "water 1m",
            "Banner-Type: water 1m": "water 1m",
            "Banner_Type: water 1m": "water 1m",
            "Banner Type , water 1m": "water 1m",
            "Banner Type - water 1m": "water 1m",
            "Banner Type = water 1m": "water 1m",
            "Bunner Type: water 1m": "water 1m",
            "Banner Ty: water 1m": "water 1m",
            "Banner: water 1m": "water 1m",
            "Banner - water 1m": "water 1m",
            "Banner, water 1m": "water 1m",
            "Banner / water 1m": "water 1m",
            "Banner : water 1m": "water 1m",
            "Banner :: water 1m": "water 1m",
            "Banner Type:: water 1m": "water 1m",
            "Banner Type ： water 1m": "water 1m",
            "BANNER/TYPE=water 1m": "water 1m",
            "BANNER.TYPE: water 1m": "water 1m",
            "Banner Type\t: water 1m": "water 1m",
            "Banner  Type  water 1m": "water 1m",
            "Banner Tye: water 1m": "water 1m",
            "Bannner Tpye - water 1m": "water 1m",
            "Baner Type: water 1m": "water 1m",
            "### Banner Type: water 1m": "water 1m",
            "- Banner Type: water 1m": "water 1m",
            "• Banner Type: water 1m": "water 1m",
            "1. Banner Type: water 1m": "water 1m",
            "Banner:": "",
            "Banner Type:": "",
        }
        for line, expected in variants.items():
            with self.subTest(line=line):
                self.assertTrue(has_banner_label(line))
                self.assertEqual(extract_banner_text(line), expected)

    def test_banner_words_inside_other_fields_are_not_labels(self):
        for text in (
            "POSM: Banner IZE 1",
            "Remark Issues: old banner broken",
            "Daily Summary Not Banner Report",
            "Banner Mapping",
        ):
            with self.subTest(text=text):
                self.assertFalse(has_banner_label(text))
                self.assertEqual(extract_banner_text(text), "")

    def test_only_same_line_value_is_extracted(self):
        text = "Banner Type: Unknown text 123\nPOSM: Banner IZE 1\nPROGRAM:"
        self.assertEqual(extract_banner_text(text), "Unknown text 123")

    def test_blank_outlet_preserves_banner_for_review(self):
        text = (
            "Dealer: PUS5\nOutlet Name:\nPhone:\nOutlet Type:\n"
            "Banner Type: IZE 1\nPOSM:\nPROGRAM:"
        )
        form = parse_form(text)
        self.assertIsNotNone(form)
        self.assertEqual(form.outlet_name, "")
        self.assertEqual(form.phone, "")
        self.assertEqual(form.banner_text, "IZE 1")

    def test_day19_cks1_edited_caption_keeps_all_three_banners(self):
        text = """Dealer: CKS1
Outlet Name:
Phone:
Outlet :
Banner Type: c-sport2/Exprezz 2/wurkz 2
POSM:
PROGRAM:
Emergency Outlet:
Attacking Stock Outlet:
Tour Program Outlet:
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display :
*Remark Issues:"""
        result = validate_report(
            text, "CKS1", BannerNormalizer(ROOT / "config" / "banner_aliases.json")
        )
        self.assertTrue(result.is_report_candidate)
        self.assertFalse(result.is_valid)
        self.assertIsNotNone(result.form)
        self.assertIn("MISSING_REQUIRED_VALUE", result.error_codes)
        self.assertEqual(
            {
                item.official_name: item.quantity
                for item in result.items
                if item.status == "OK"
            },
            {"C-Sport": 2, "Exprez": 2, "Wurkz": 2},
        )

    def test_empty_punctuation_and_zero_values_are_not_reportable(self):
        excluded = [
            "", " ", ".", "...", ".....", "…", "0", "00", "0.0", "N/A", "-",
            "New Banner", "No Banner",
            "Beer:0/ Soft Drink:0/ Water: 0",
            "Beer: 0 / Soft Drink: /Water:0",
            "Beer... / Soft Drink: New Banner / Water: .........",
            "Beer.... / Soft Drink: New Banner / Water: ............",
        ]
        for value in excluded:
            with self.subTest(value=value):
                self.assertFalse(has_meaningful_banner_text(value))

        for value in [
            "Dazz 1", "Unknown Banner", "1", "0.8",
            "Beer:1/ Soft Drink:0/ Water:0",
            "Beer:0/ Soft Drink:2/ Water:0",
            "Beer:0/ Soft Drink:0/ Water:1",
        ]:
            with self.subTest(value=value):
                self.assertTrue(has_meaningful_banner_text(value))

    def test_rebuild_clears_stale_invalid_row_after_parser_fix(self):
        raw = (
            "Dealer:KCG4\nOutlet Nam: ម៉ៃ ស៊ីហ្វូដ\nPhone :0\n"
            "Outlet Type: Horeca\nBanner Type : CBB 1\nPOSM:\nPROGRAM:\n"
            "* Product Display :Yes\n*Remark Issues: No"
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            db = Database(Path(temp_dir) / "banner.db")
            with db.connect() as con:
                con.execute(
                    "INSERT INTO telegram_groups VALUES(?,?,?,?,?,?,?)",
                    (-1001, "Execution KCG4", "R4", "KCG4", "EXECUTION", 1,
                     datetime.now(timezone.utc).isoformat()),
                )
                con.execute(
                    """INSERT INTO banner_forms(
                         group_id,message_id,submitted_at,sender_id,sender_name,sender_username,
                         region,dealer,form_dealer,outlet_name,phone,outlet_type,
                         original_banner_text,gps_status,parse_status,raw_text)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (-1001, 253450, "2026-09-29T22:06:41+07:00", 1, "Sender", "",
                     "R4", "KCG4", "KCG4", "", "0", "ON", "CBB 1",
                     "GPS_MISSING", "NEED_REVIEW", raw),
                )
                con.execute(
                    """INSERT INTO invalid_reports(
                         group_id,message_id,submitted_at,sender_id,sender_name,sender_username,
                         region,dealer,error_codes,error_message,raw_text,alert_sent)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?,0)""",
                    (-1001, 253450, "2026-09-29T22:06:41+07:00", 1, "Sender", "",
                     "R4", "KCG4", "MISSING_LABEL", "Old parser error", raw),
                )

            db.rebuild_banner_details(
                BannerNormalizer(ROOT / "config" / "banner_aliases.json"),
                "2026-09-29", "2026-09-29",
            )

            with db.connect() as con:
                form = con.execute(
                    "SELECT outlet_name,parse_status FROM banner_forms WHERE message_id=253450"
                ).fetchone()
                invalid = con.execute(
                    "SELECT 1 FROM invalid_reports WHERE message_id=253450"
                ).fetchone()
            self.assertEqual(form["outlet_name"], "ម៉ៃ ស៊ីហ្វូដ")
            self.assertEqual(form["parse_status"], "OK")
            self.assertIsNone(invalid)


if __name__ == "__main__":
    unittest.main()
