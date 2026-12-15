import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import openpyxl

from banner_tracker.parasol_exporter import export_parasol_workbook
from banner_tracker.parasol_parser import (
    PARASOL_BRANDS,
    ParasolReport,
    deduplicate_parasol_reports,
    extract_coordinates,
    extract_posm_parasol_count,
    is_parasol_report,
    normalize_outlet_type,
    parse_parasol_brand_matrix,
    parse_parasol_chat_transcript,
    parse_parasol_report,
)


SAMPLE_POSM_REPORT = """Dealer: CA1
Outlet Name: Heng Heng Shop
Phone: 012345678
Outlet Type: DS
POSM: Parasol 2
PROGRAM: Emergency Outlet
Water: 1
C-Cola: 1
* Product Display: Yes
"""

SAMPLE_4SKU_REPORT = """Dealer: KKG3
Outlet Name: Phally Minimart
Phone: +855964822251
Outlet Type: WS
PROGRAM: Tour Program
Water: 1
C-Cola: 1
CB ED: 1
Exprez: 1
* Product Display: Yes
"""


class ParasolParserTests(unittest.TestCase):
    def test_condition_a_posm_qualification(self):
        self.assertTrue(is_parasol_report(SAMPLE_POSM_REPORT))
        self.assertEqual(extract_posm_parasol_count("Parasol 2"), 2)

    def test_condition_b_4sku_qualification(self):
        self.assertTrue(is_parasol_report(SAMPLE_4SKU_REPORT))

    def test_outlet_type_normalization(self):
        self.assertEqual(normalize_outlet_type("DS"), "DS")
        self.assertEqual(normalize_outlet_type("Dealer Shop"), "DS")
        self.assertEqual(normalize_outlet_type("D/S"), "DS")
        self.assertEqual(normalize_outlet_type("WS"), "WS")
        self.assertEqual(normalize_outlet_type("Wholesale"), "WS")
        self.assertEqual(normalize_outlet_type("Retail"), "Other Outlet")
        self.assertEqual(normalize_outlet_type(""), "Other Outlet")

    def test_coordinates_extraction(self):
        url = "https://maps.google.com/maps?q=11.664322,104.779886&ll=11.664322,104.779886&z=16"
        coords = extract_coordinates(url)
        self.assertIsNotNone(coords)
        self.assertAlmostEqual(coords[0], 11.664322, places=4)
        self.assertAlmostEqual(coords[1], 104.779886, places=4)

    def test_brand_matrix_extraction(self):
        text = "POSM: Wurkz Parasol 1, Dazz 2, Water 1"
        counts = parse_parasol_brand_matrix(text, "")
        self.assertEqual(counts["Wurkz"], 1)
        self.assertEqual(counts["Dazz"], 2)
        self.assertEqual(counts["Water"], 1)
        self.assertEqual(counts["CBC"], 0)
        self.assertEqual(len(counts), 15)
        for b in PARASOL_BRANDS:
            self.assertIn(b, counts)

    def test_deduplication(self):
        rep1 = ParasolReport(dealer="CA1", message_id=100, outlet_name="Shop A", phone="012345678", day="18", month="Nov")
        rep2 = ParasolReport(dealer="CA1", message_id=100, outlet_name="Shop A", phone="012345678", day="18", month="Nov")
        rep3 = ParasolReport(dealer="CA1", message_id=101, outlet_name="Shop B", phone="098765432", day="18", month="Nov")
        deduped = deduplicate_parasol_reports([rep1, rep2, rep3])
        self.assertEqual(len(deduped), 2)
        self.assertEqual(deduped[0].no, 1)
        self.assertEqual(deduped[1].no, 2)

    def test_export_parasol_workbook(self):
        template_path = Path("templates/Template_Parasol_Tracking.xlsx")
        if not template_path.exists():
            template_path = Path("templates/Template_Calendar_Tracking.xlsx")
        with tempfile.TemporaryDirectory() as tmp:
            out_file = Path(tmp) / "Test_Parasol_Export.xlsx"
            rep = ParasolReport(
                region="R1",
                dealer="CA1",
                outlet_name="Test Outlet",
                outlet_type="DS",
                phone="012345678",
                posm="Parasol 1",
                program="Emergency",
                latitude=11.664322,
                longitude=104.779886,
                image="https://t.me/c/3887339884/123",
                province="Phnom Penh",
                district="Praek Pnov",
                has="Yes",
                message_date="2026-11-18 10:00:00",
                message_id=123,
                sender="Tester",
                raw=SAMPLE_POSM_REPORT,
                day="18",
                month="Nov",
                total_parasol=1,
                brand_counts={"CBC": 1, "Water": 1},
            )
            exported = export_parasol_workbook(template_path, out_file, [rep], "2026-11-01", "2026-11-30")
            self.assertTrue(exported.exists())
            wb = openpyxl.load_workbook(exported, data_only=False)
            self.assertIn("Deployed_Telegram", wb.sheetnames)
            self.assertIn("_Banner_Formula_Data", wb.sheetnames)
            ws_dep = wb["Deployed_Telegram"]
            self.assertEqual(ws_dep.cell(3, 3).value, "CA1")
            self.assertEqual(ws_dep.cell(3, 4).value, "Test Outlet")
            self.assertEqual(ws_dep.cell(3, 21).value, 1)
            ws_bfd = wb["_Banner_Formula_Data"]
            self.assertEqual(ws_bfd.cell(2, 1).value, "CA1|123")
            self.assertEqual(ws_bfd.cell(2, 4).value, 1)  # CBC
            wb.close()

    def test_forwarded_sender_resolves_original_author_not_bot(self):
        from types import SimpleNamespace
        from parasol_scraper import _resolve_original_sender_name

        # Case 1: Transcript with Forwarded from BO Vannoy under SO_Controller_Bot
        transcript = """[26/11/2026 09:42] SO_Controller_Bot:
Forwarded from BO Vannoy
[ 1 photo ]

Dealer: CUK7
Outlet Name: Che Na
Phone: 0969782686
Outlet Type: DS
POSM: Parasol 1
"""
        reps = parse_parasol_chat_transcript(transcript)
        self.assertEqual(len(reps), 1)
        self.assertEqual(reps[0].sender, "BO Vannoy")

        # Case 2: Live Telethon message with fwd_from.from_id (from_name=None) and cached user
        msg_cached = SimpleNamespace(
            sender_id=99999,
            sender=SimpleNamespace(first_name="SO_Controller_Bot", last_name="", username="SO_Controller_Bot"),
            fwd_from=SimpleNamespace(from_name=None, from_id=SimpleNamespace(user_id=123456)),
            forward=None,
        )
        cache = {123456: "BO Vannoy"}
        # Run coroutine synchronously without socketpair
        coro = _resolve_original_sender_name(msg_cached, None, cache)
        try:
            coro.send(None)
        except StopIteration as stop:
            resolved = stop.value
        self.assertEqual(resolved, "BO Vannoy")

        # Case 3: Live Telethon message with msg.forward.sender populated from getHistory
        msg_fwd_obj = SimpleNamespace(
            sender_id=99999,
            sender=SimpleNamespace(first_name="SO_Controller_Bot", last_name="", username="SO_Controller_Bot"),
            fwd_from=SimpleNamespace(from_name=None, from_id=SimpleNamespace(user_id=777888)),
            forward=SimpleNamespace(sender=SimpleNamespace(first_name="BO", last_name="Vannoy", username="bovannoy")),
        )
        cache2 = {}
        coro2 = _resolve_original_sender_name(msg_fwd_obj, None, cache2)
        try:
            coro2.send(None)
        except StopIteration as stop:
            resolved2 = stop.value
        self.assertEqual(resolved2, "BO Vannoy")
        self.assertEqual(cache2[777888], "BO Vannoy")

        # Case 4: Forwarded message whose peer cannot be resolved must NEVER fall back to SO_Controller_Bot
        msg_unresolved = SimpleNamespace(
            sender_id=99999,
            sender=SimpleNamespace(first_name="SO_Controller_Bot", last_name="", username="SO_Controller_Bot", bot=True),
            fwd_from=SimpleNamespace(from_name=None, from_id=SimpleNamespace(user_id=555444), post_author=None),
            forward=None,
        )
        cache3 = {}
        coro3 = _resolve_original_sender_name(msg_unresolved, None, cache3)
        try:
            coro3.send(None)
        except StopIteration as stop:
            resolved3 = stop.value
        self.assertNotIn("SO_Controller_Bot", resolved3)
        self.assertEqual(resolved3, "User 555444")

    def test_nbsp_outlet_name_and_missing_colon(self):
        text_nbsp = (
            "Dealer: KPT2\n"
            "Outlet\xa0 Name: Che Kimhan\n"
            "Phone: 012345678\n"
            "Outlet Type: DS\n"
            "POSM: parasol\n"
            "PROGRAM:\n"
            "Emergency Outlet:\n"
        )
        rep = parse_parasol_report(text_nbsp, message_id=33636, sender="BO Vannoy")
        self.assertIsNotNone(rep)
        self.assertEqual(rep.outlet_name, "Che Kimhan")
        self.assertEqual(rep.program, "")
        self.assertEqual(rep.total_parasol, 1)  # must NOT grab '2' from KPT2

        text_no_colon = (
            "Dealer: KPT2\n"
            "Outlet\xa0 Name Sangha\n"
            "Phone: 098765432\n"
            "POSM: ឆ័ត្រធំ1\n"
            "PROGRAM:\n"
            "Key Wholesale:\n"
        )
        rep2 = parse_parasol_report(text_no_colon, message_id=34293, sender="BO Vannoy")
        self.assertIsNotNone(rep2)
        self.assertEqual(rep2.outlet_name, "Sangha")
        self.assertEqual(rep2.program, "")
        self.assertEqual(rep2.total_parasol, 1)

    def test_empty_posm_does_not_swallow_program_line(self):
        text = (
            "Dealer: KCG4\n"
            "Outlet Name: ចែ សុខុម\n"
            "Phone: 0974029709\n"
            "Outlet Type:\n"
            "Banner Type:\n"
            "POSM:\n"
            "PROGRAM:\n"
            "Emergency Outlet:\n"
            "Water:\n"
            "C-Cola:\n"
            "Ize PET 300mL:\n"
            "Ize PET 1500mL:\n"
        )
        # Empty POSM and empty 4-SKU should NOT qualify and POSM must not capture 'PROGRAM:'
        self.assertFalse(is_parasol_report(text))

    def test_brand_matrix_ignores_bottle_volumes_and_empty_lines(self):
        raw = (
            "Dealer: KPT2\n"
            "Outlet Name: Test Shop\n"
            "POSM: Parasol 1\n"
            "Water: 1500ml:\n"
            "C-Cola:300mL:\n"
            "Ize 330 : 3\n"
            "Ize PET 300mL:\n"
            "Ize PET 1500mL:\n"
        )
        counts = parse_parasol_brand_matrix("Parasol 1", raw)
        self.assertEqual(counts["Water"], 0)
        self.assertEqual(counts["C-Cola"], 0)
        self.assertEqual(counts["IZE"], 3)

    def test_65_group_mode_excludes_calendar_and_non_parasol_posm(self):
        calendar_msg = (
            "Dealer: CA1\n"
            "Outlet Name: Shop Calendar\n"
            "Phone: 012345678\n"
            "Outlet Type: DS\n"
            "POSM: Calendar 1\n"
            "Water: 1\n"
            "C-Cola: 1\n"
            "CB ED: 1\n"
            "Exprez: 1\n"
        )
        banner_msg = (
            "Dealer: CA1\n"
            "Outlet Name: Shop Banner\n"
            "Phone: 012345678\n"
            "POSM: Banner 1\n"
        )
        no_posm_msg = (
            "Dealer: CA1\n"
            "Outlet Name: Shop None\n"
            "Phone: 012345678\n"
            "POSM: No\n"
        )
        khmer_parasol_msg = (
            "Dealer: BTY8\n"
            "Outlet Name: ប៉ុក បូផា\n"
            "Phone: 0966347659\n"
            "POSM: ឆ័ត្រធំ1\n"
        )
        umbrella_msg = (
            "Dealer: CA3\n"
            "Outlet Name: Mak Sreyna\n"
            "Phone: 078657428\n"
            "Outlet Type: DS\n"
            "POSM: Umbrella\n"
        )
        self.assertFalse(is_parasol_report(calendar_msg, require_parasol_keyword=True))
        self.assertFalse(is_parasol_report(banner_msg, require_parasol_keyword=True))
        self.assertFalse(is_parasol_report(no_posm_msg, require_parasol_keyword=True))
        self.assertFalse(is_parasol_report(umbrella_msg, require_parasol_keyword=True))
        self.assertFalse(is_parasol_report(umbrella_msg, require_parasol_keyword=False))
        self.assertTrue(is_parasol_report(khmer_parasol_msg, require_parasol_keyword=True))
        self.assertTrue(is_parasol_report(SAMPLE_4SKU_REPORT, require_parasol_keyword=True))

    def test_deduplication_by_outlet_phone_and_gps_radius(self):
        # Screenshot 1: Chanvanny (blank phone) + Chanvanny (098777785) at identical GPS -> 1 row with phone merged
        chanvanny_1 = ParasolReport(
            dealer="CA6", message_id=173900, outlet_name="Chanvanny", outlet_type="DS",
            phone="", latitude=11.540186, longitude=104.9602499, day="21", month="Nov",
        )
        chanvanny_2 = ParasolReport(
            dealer="CA6", message_id=173906, outlet_name="Chanvanny", outlet_type="DS",
            phone="098777785", latitude=11.540186, longitude=104.9602499, day="21", month="Nov",
        )
        # Screenshot 2: Visal + Visal ~38.5m apart with blank phone -> 1 row
        visal_1 = ParasolReport(
            dealer="CA6", message_id=173788, outlet_name="Visal", outlet_type="DS",
            phone="", latitude=11.539514, longitude=104.961712, day="21", month="Nov",
        )
        visal_2 = ParasolReport(
            dealer="CA6", message_id=173792, outlet_name="Visal", outlet_type="DS",
            phone="", latitude=11.539276, longitude=104.9614565, day="21", month="Nov",
        )
        # Non-duplicate nearby outlets (~31m apart, different names & phones) -> keep BOTH
        mak_nita = ParasolReport(
            dealer="CA6", message_id=173888, outlet_name="Mak Nita", outlet_type="DS",
            phone="012267432", latitude=11.547051, longitude=104.9561294, day="21", month="Nov",
        )
        boret = ParasolReport(
            dealer="CA6", message_id=173896, outlet_name="បូរ៉េត ស៊ុបល្ងាច", outlet_type="DS",
            phone="010625568", latitude=11.547091, longitude=104.9558459, day="21", month="Nov",
        )

        deduped = deduplicate_parasol_reports([mak_nita, boret, chanvanny_1, chanvanny_2, visal_1, visal_2])
        self.assertEqual(len(deduped), 4)
        by_name = {r.outlet_name: r for r in deduped}
        self.assertIn("Mak Nita", by_name)
        self.assertIn("បូរ៉េត ស៊ុបល្ងាច", by_name)
        self.assertIn("Chanvanny", by_name)
        self.assertIn("Visal", by_name)
        self.assertEqual(by_name["Chanvanny"].phone, "098777785")

    def test_smr5_screenshots_attached_digits_typos_and_multiline_posm(self):
        # Screenshot 1: POSM:Parason1 + Poster sticker1 on next line + Water1500ml:4 + Expres:2
        shot1 = (
            "Dealer:SMR5\n"
            "Outlet  Name:ឡាក់ លីកា\n"
            "Phone:085213680\n"
            "Outlet Type: Rt\n"
            "Banner Type :\n"
            "POSM:Parason1\n"
            "Poster sticker1\n"
            "PROGRAM:\n"
            "Emergency Outlet:No\n"
            "Water1500ml:4\n"
            "C-Cola:1\n"
            "Expres:2\n"
        )
        # Screenshot 2: POSM:parasol1 + Water:7ct + C-Cola250ml: + Expres:1 + C.ED:1
        shot2 = (
            "Dealer: SMR5\n"
            "Outlet Name: ចែ សឿត\n"
            "Phone : 0886997921\n"
            "Outlet Type:RT\n"
            "POSM:parasol1\n"
            "PROGRAM:\n"
            "Water:7ct\n"
            "C-Cola250ml:\n"
            "Expres:1\n"
            "C.ED:1\n"
        )
        # Screenshot 4: POSM:parasol1 + C-Colaml:1 + Expres:1 + C.ED:2
        shot4 = (
            "Dealer: SMR5\n"
            "Outlet Name:ចែ ធឿ\n"
            "Phone : 0978537272\n"
            "Outlet Type:RT\n"
            "POSM:parasol1\n"
            "Water:10\n"
            "C-Colaml:1\n"
            "Expres:1\n"
            "C.ED:2\n"
        )
        # Next-line POSM and typo variations
        next_line_posm = (
            "Dealer: SMR5\n"
            "Outlet Name: Shop NextLine\n"
            "Phone: 012345678\n"
            "POSM:\n"
            "Parosol 2\n"
            "PROGRAM:\n"
        )
        # Poster sticker1 alone (NO parasol) must still be excluded
        sticker_only = (
            "Dealer: SMR5\n"
            "Outlet Name: Shop Sticker\n"
            "Phone: 012345678\n"
            "POSM: Poster sticker1\n"
            "PROGRAM:\n"
        )

        rep1 = parse_parasol_report(shot1, message_id=1, require_parasol_keyword=True)
        self.assertIsNotNone(rep1)
        self.assertEqual(rep1.outlet_name, "ឡាក់ លីកា")
        self.assertEqual(rep1.posm, "Parason1")
        self.assertEqual(rep1.total_parasol, 1)
        self.assertEqual(rep1.brand_counts["Water"], 4)
        self.assertEqual(rep1.brand_counts["Exprez"], 2)

        rep2 = parse_parasol_report(shot2, message_id=2, require_parasol_keyword=True)
        self.assertIsNotNone(rep2)
        self.assertEqual(rep2.posm, "parasol1")
        self.assertEqual(rep2.total_parasol, 1)
        self.assertEqual(rep2.brand_counts["Water"], 7)
        self.assertEqual(rep2.brand_counts["C-ED"], 1)

        rep4 = parse_parasol_report(shot4, message_id=4, require_parasol_keyword=True)
        self.assertIsNotNone(rep4)
        self.assertEqual(rep4.brand_counts["C-Cola"], 1)
        self.assertEqual(rep4.brand_counts["C-ED"], 2)

        rep_nl = parse_parasol_report(next_line_posm, message_id=5, require_parasol_keyword=True)
        self.assertIsNotNone(rep_nl)
        self.assertEqual(rep_nl.total_parasol, 2)

        self.assertEqual(extract_posm_parasol_count("Parasol2"), 2)
        self.assertEqual(extract_posm_parasol_count("2Parasol"), 2)
        self.assertEqual(extract_posm_parasol_count("ឆ័ត្រធំ ២"), 2)
        self.assertFalse(is_parasol_report(sticker_only, require_parasol_keyword=True))

    def test_4sku_count_is_one_and_dealer_normalizes_for_summary_match(self):
        # Parasol (4-SKU) must NEVER count as 4 parasols — always 1!
        self.assertEqual(extract_posm_parasol_count("Parasol (4-SKU)"), 1)
        rep_4sku = parse_parasol_report(SAMPLE_4SKU_REPORT, message_id=900, group_dealer="KKG3", group_region="R3")
        self.assertIsNotNone(rep_4sku)
        self.assertEqual(rep_4sku.posm, "Parasol (4-SKU)")
        self.assertEqual(rep_4sku.total_parasol, 1)

        # Non-canonical Dealer text ('R1-CA5', 'CA6 SO', 'SMR') must normalize to canonical 65-dealer code
        for raw_dealer, grp_dealer, expected in (
            ("R1-CA5", "CA5", "CA5"),
            ("CA6 SO", "CA6", "CA6"),
            ("SMR", "SMR5", "SMR5"),
            ("SO", "BTB1", "BTB1"),
        ):
            msg = f"Dealer: {raw_dealer}\nOutlet Name: Test Shop\nPhone: 012345678\nPOSM: Parasol 1\n"
            rep = parse_parasol_report(msg, message_id=901, group_dealer=grp_dealer, require_parasol_keyword=True)
            self.assertIsNotNone(rep)
            self.assertEqual(rep.dealer, expected)

    def test_60_plus_parasol_variants_all_match(self):
        from banner_tracker.parasol_parser import PARASOL_KEYWORD_VARIANTS

        self.assertGreaterEqual(len(PARASOL_KEYWORD_VARIANTS), 50)
        for variant in PARASOL_KEYWORD_VARIANTS:
            msg = f"Dealer: SMR5\nOutlet Name: Shop\nPhone: 012345678\nPOSM: {variant}1\n"
            self.assertTrue(
                is_parasol_report(msg, require_parasol_keyword=True),
                f"Expected variant '{variant}1' to qualify as Parasol",
            )

    def test_single_day_merge_existing_preserves_mtd_days(self):
        from banner_tracker.parasol_exporter import load_parasol_reports_from_workbook

        template_path = Path("templates/Template_Parasol_Tracking.xlsx")
        if not template_path.exists():
            template_path = Path("templates/Template_Calendar_Tracking.xlsx")

        with tempfile.TemporaryDirectory() as tmp:
            out_file = Path(tmp) / "CMFB_Parasol_2027_Tracking in 2026-11.xlsx"
            rep_day29 = ParasolReport(
                region="R1", dealer="CA1", outlet_name="Shop Day 29", outlet_type="DS",
                phone="012345678", posm="Parasol 1", latitude=11.66, longitude=104.77,
                image="https://t.me/c/123/29", province="Phnom Penh", district="Praek Pnov",
                has="Yes", message_date="2026-11-29 10:00:00", message_id=29,
                sender="Tester 1", raw="raw29", day="29", month="Nov", total_parasol=1,
                brand_counts={"CBC": 1},
            )
            export_parasol_workbook(
                template_path, out_file, [rep_day29],
                date_from="2026-11-29", date_to="2026-11-29",
                merge_existing=False, export_from="2026-11-01", export_to="2026-11-29",
            )

            # Now run single_day for 2026-11-30 with merge_existing=True
            rep_day30 = ParasolReport(
                region="R7", dealer="SNL6", outlet_name="Shop Day 30", outlet_type="DS",
                phone="0978827726", posm="Parasol 1", latitude=12.17, longitude=106.44,
                image="https://t.me/c/456/30", province="Kratie", district="Snuol",
                has="Yes", message_date="2026-11-30 09:00:00", message_id=30,
                sender="Tester 2", raw="raw30", day="30", month="Nov", total_parasol=2,
                brand_counts={"Wurkz": 2},
            )
            export_parasol_workbook(
                template_path, out_file, [rep_day30],
                date_from="2026-11-30", date_to="2026-11-30",
                merge_existing=True, export_from="2026-11-01", export_to="2026-11-30",
            )

            loaded = load_parasol_reports_from_workbook(out_file)
            self.assertEqual(len(loaded), 2)
            self.assertEqual([r.outlet_name for r in loaded], ["Shop Day 29", "Shop Day 30"])
            self.assertEqual(loaded[0].brand_counts["CBC"], 1)
            self.assertEqual(loaded[1].brand_counts["Wurkz"], 2)

            wb = openpyxl.load_workbook(out_file, data_only=False)
            ws_cal = wb["Calendar(R1-R8)"]
            self.assertEqual(ws_cal.cell(4, 3).value, "From 01/11/2026 ==> 30/11/2026")
            wb.close()


if __name__ == "__main__":
    unittest.main()
