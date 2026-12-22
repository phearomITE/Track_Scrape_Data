"""Tests for CMFB Cooler Box 22L (POSM to Outlet Wedding) parser, exporter, and scraper."""
from __future__ import annotations

import asyncio
from datetime import datetime, timezone
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

from banner_tracker.cooler_box_exporter import (
    export_cooler_box_workbook,
    load_cooler_box_reports_from_workbook,
)
from banner_tracker.cooler_box_parser import (
    extract_cooler_box_qty,
    is_cooler_box_report,
    parse_cooler_box_report,
)
from cooler_box_scraper import _extract_from_messages

PROJECT = Path(__file__).resolve().parents[1]


def test_khmer_digits_and_all_cooler_box_variants():
    assert extract_cooler_box_qty("ធុង២២លីត្រ៤") == 4
    assert extract_cooler_box_qty("ធុង២២លីត្រ8") == 8
    assert extract_cooler_box_qty("ធុង22លីត្រ2") == 2
    assert extract_cooler_box_qty("ធុង២២លី2") == 2
    assert extract_cooler_box_qty("-ធុងទឹកកក 22L: 2") == 2
    assert extract_cooler_box_qty("*ធុង 22L : 4 ( ឈុត ផ្គួប)") == 4
    assert extract_cooler_box_qty("ធុងទឹក=4") == 4
    assert extract_cooler_box_qty("Remark : សៀវភៅ 6 ធុង 4") == 4
    assert extract_cooler_box_qty("Cooler Box : 10 box") == 10
    assert extract_cooler_box_qty("Cooler Box ::2 cooler Box") == 2
    assert extract_cooler_box_qty("#Cooler Box: 4 ធុង") == 4
    assert extract_cooler_box_qty("**#Cooler Box:** 5 ធុង") == 5
    assert extract_cooler_box_qty("*Claim CoolerBox = 6") == 6


def test_dedup_removes_album_id_duplicates_but_keeps_separate_weddings():
    from banner_tracker.cooler_box_parser import deduplicate_cooler_box_reports

    raw_dup = "-តំបន់(Region) : R2\n-ដេប៉ូ(Dealer) : TAK2\n-DMS Code : 9064043\n-ឈ្មោះម៉ូយWS : អ៉ី យឿន\n-លេខទូរស័ព្ទ: 0978096779\nRemark : សៀវភៅ 6 ធុង 4"
    r1 = parse_cooler_box_report(raw_dup, topic_name="R2-TAK2", message_id=371, message_date=datetime(2026, 12, 2, 10, 46, 48))
    r2 = parse_cooler_box_report(f"**{raw_dup}**", topic_name="R2-TAK2", message_id=374, message_date=datetime(2026, 12, 2, 10, 46, 50), photo_count=1, image_url="https://t.me/c/1/2/374")
    # Different wedding at same wholesale outlet must NOT be collapsed
    raw_other = raw_dup.replace("0978096779", "0979999999")
    r3 = parse_cooler_box_report(raw_other, topic_name="R2-TAK2", message_id=400, message_date=datetime(2026, 12, 2, 11, 0, 0))
    assert r1 and r2 and r3
    deduped = deduplicate_cooler_box_reports([r1, r2, r3])
    assert len(deduped) == 2
    assert deduped[0].image == "https://t.me/c/1/2/374"


def test_parse_ktr4_khmer_numeral_and_exclude_wrong_group_outlet_visit():
    ktr4 = """
    -តំបន់(Region) : R3
    -ដេប៉ូ(Dealer) : KTR4
    +ទិញពីWholesale
    -DMS Code : 9125297
    -ឈ្មោះWS :  ចែ យ៉ាង
    -ប្រភេទកម្មវិធី : ខួបកំណើត
    -ឈ្មោះម្ចាស់កម្មវិធី :លោក ឡៃ លីណា
    -លេខទូរស័ព្ទ: 099 392 926
    -ស្រាបៀរកម្ពុជាសរ : 100កេស
    -ទឹកកម្ពុជា350ml: 50កេស
    -ភេសជ្ជៈអាយស៍250ml :25កេស
    ធុង២២លីត្រ៤
    """
    rep = parse_cooler_box_report(
        ktr4,
        topic_name="R3-KTR4",
        sender="វ៉ន គន្ធី",
        telegram_id="1909860800",
        message_date=datetime(2026, 12, 12, 9, 52, 12),
        message_id=830,
        photo_count=1,
    )
    assert rep is not None
    assert (rep.region, rep.dealer) == ("R3", "KTR4")
    assert rep.dms_code == "9125297"
    assert rep.outlet_name == "ចែ យ៉ាង"
    assert rep.program == "Birthday"
    assert rep.total_cooler_box == 4
    assert rep.beer_ctns == 100
    assert rep.water_ctns == 50
    assert rep.soft_drink_ctns == 25
    assert rep.telegram_id == "1909860800"

    # Daily Outlet Visit / Product Display form posted in wrong group must be excluded
    wrong_group = """
    Dealer: CA8
    Outlet Name: Seng Vuchea
    Phone:012344111
    Outlet Type:DS
    Banner Type :
    POSM:
    PROGRAM:
    Emergency Outlet:
    Attacking Stock Outlet:
    Tour Program Outlet:
    Key Wholesale:
    * Product Display : Yes
    *Remark Issuesu :
    """
    assert not is_cooler_box_report(wrong_group)


def test_extract_from_messages_topic_priority_and_telegram_id():
    t0 = datetime(2026, 12, 14, 3, 10, tzinfo=timezone.utc)
    fwd = SimpleNamespace(from_id=SimpleNamespace(user_id=584012185), from_name="Beng Vireak", post_author="")
    m1 = SimpleNamespace(
        id=790,
        grouped_id=None,
        photo=object(),
        media=None,
        geo=None,
        text="Region: R1\nDealer: CA1\nOutlet Code: 9167615\nOutlet Name: ចែចិន្តា\nPhone: 0317778912\n#Cooler Box: 4 ធុង",
        date=t0,
        sender_id=999,
        sender=None,
        fwd_from=fwd,
        reply_to=None,
    )
    dialog = SimpleNamespace(id=-1003938168678, entity=SimpleNamespace(id=3938168678, username=""))
    reports = asyncio.run(
        _extract_from_messages(
            messages=[m1],
            dialog=dialog,
            topic_id=99,
            topic_name="R5-KRG7",
            from_date=None,
            to_date=None,
            tz=timezone.utc,
            client=None,
            sender_cache={},
            geo_resolver=None,
        )
    )
    assert len(reports) == 1
    r = reports[0]
    # Topic R5-KRG7 overrides copy-pasted R1-CA1 text
    assert (r.region, r.dealer) == ("R5", "KRG7")
    assert r.total_cooler_box == 4
    assert r.telegram_id == "584012185"
    assert r.image == "https://t.me/c/3938168678/99/790"


def test_export_and_reload_roundtrip(tmp_path: Path):
    rep = parse_cooler_box_report(
        "Region: R1\nDealer: CA1\nOutlet Name: Ni Ta\nOutlet Code: 9062388\nPhone: 017333018\n#Cooler Box: 2\n#weding Book: 4",
        topic_name="R1-CA1",
        sender="Hon Narin",
        telegram_id="6667478172",
        message_date=datetime(2026, 12, 12, 12, 13, 7),
        message_id=859,
        image_url="https://t.me/c/3938168678/2/859",
        photo_count=1,
    )
    assert rep is not None
    out = tmp_path / "CMFB_Cooler_Box_22L_Tracking.xlsx"
    exported = export_cooler_box_workbook(
        PROJECT / "templates" / "Template_Parasol_Tracking.xlsx",
        out,
        [rep],
        date_from="2026-12-01",
        date_to="2026-12-15",
    )
    wb = load_workbook(exported, data_only=False)
    assert "Cooler Box 22L(R1-R8)" in wb.sheetnames
    assert "Performance by District" in wb.sheetnames
    assert "Deployed_Telegram" in wb.sheetnames
    ws_dep = wb["Deployed_Telegram"]
    assert ws_dep["U2"].value == "Total Cooler Box 22L"
    assert ws_dep["U3"].value == 2
    assert ws_dep["V3"].value == "9062388"
    assert ws_dep["W3"].value == 4
    assert ws_dep["AA3"].value == "R1-CA1"
    assert ws_dep["AB3"].value == "6667478172"
    wb.close()

    reloaded = load_cooler_box_reports_from_workbook(exported)
    assert len(reloaded) == 1
    assert reloaded[0].total_cooler_box == 2
    assert reloaded[0].wedding_book == 4
    assert reloaded[0].telegram_id == "6667478172"


def test_single_day_merge_keeps_previous_days_and_excludes_broadcasts(tmp_path: Path):
    # Broadcast group instruction must NOT be counted as a Cooler Box report
    broadcast = (
        "ជម្រាបសួរបងៗ SS,SO\n@Cheatun_SS_CA1\n"
        "Group POSM នេះគឺតម្រូវអោយបងទម្លាក់របាយការណ៍ដែលយកធុងទឹកកកទៅជូនWholesale "
        "មិនមែនទម្លាក់ឯកសារ ធៀបការ ឬពត៌មានរបស់គូរស្វាមីភរិយាដែរទិញឈុតរោងការទេ។"
    )
    assert not is_cooler_box_report(broadcast)

    day15 = parse_cooler_box_report(
        "Region: R1\nDealer: CA1\nOutlet Name: Shop A\nOutlet Code: 9062388\n#Cooler Box: 2",
        topic_name="R1-CA1",
        sender="Hon Narin",
        message_date=datetime(2026, 12, 15, 10, 0, 0),
        message_id=1001,
    )
    day16 = parse_cooler_box_report(
        "Region: R2\nDealer: TAK2\nOutlet Name: Shop B\nOutlet Code: 9020296\n#Cooler Box: 4",
        topic_name="R2-TAK2",
        sender="Phearom LORN SO",
        message_date=datetime(2026, 12, 16, 13, 23, 50),
        message_id=1002,
    )
    assert day15 is not None and day16 is not None

    out = tmp_path / "CMFB_Cooler_Box_22L_Tracking in 2026-12.xlsx"
    export_cooler_box_workbook(
        PROJECT / "templates" / "Template_Parasol_Tracking.xlsx",
        out,
        [day15],
        date_from="2026-12-01",
        date_to="2026-12-15",
        report_month="2026-12",
        merge_existing=False,
    )
    # Now scrape single_day = 2026-12-16 with merge_existing=True -> must keep Day 15 + Day 16!
    export_cooler_box_workbook(
        PROJECT / "templates" / "Template_Parasol_Tracking.xlsx",
        out,
        [day16],
        date_from="2026-12-16",
        date_to="2026-12-16",
        report_month="2026-12",
        merge_existing=True,
    )
    merged = load_cooler_box_reports_from_workbook(out)
    assert len(merged) == 2
    assert sum(r.total_cooler_box for r in merged) == 6
    wb = load_workbook(out, data_only=False)
    assert wb["Cooler Box 22L(R1-R8)"].cell(4, 3).value == "From 15/12/2026 ==> 16/12/2026"
    wb.close()
