"""Tests for Signage-Structure Wall Banner parser, exporter, and scraper."""

from __future__ import annotations

import asyncio
import json
from datetime import datetime, timezone
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

from banner_tracker.signage_exporter import (
    export_signage_workbook,
    load_signage_reports_from_workbook,
)
from banner_tracker.signage_parser import (
    deduplicate_signage_reports,
    is_signage_report,
    parse_signage_chat_transcript,
    parse_signage_json_export,
    parse_signage_report,
)
from signage_scraper import SAMPLE_TRANSCRIPT, _extract_from_messages


def test_parse_screenshot_exact_format():
    text = """
    Region:R1
    Dealer:CA7
    DMS Code: 9062967
    Outlet Name: ស្រី នាង
    Telephone:012853957
    Outlet Type:D/S
    Request Type: change skin
    Signage Type: Banner Signage
    Brand: Wurkz
    Face:1
    Village:
    Commune: បែកចាន
    District: អង្គស្នួល
    Province:កណ្តាល
    """
    assert is_signage_report(text)
    rep = parse_signage_report(text, topic_name="R1-CA7", photo_count=1, latitude=11.5312, longitude=104.7654)
    assert rep is not None
    assert rep.region == "R1"
    assert rep.dealer == "CA7"
    assert rep.dms_code == "9062967"
    assert rep.outlet_name == "ស្រី នាង"
    assert rep.telephone == "012853957"
    assert rep.outlet_type == "DS"
    assert rep.request_type == "change skin"
    assert rep.signage_type == "Banner Signage"
    assert rep.brand == "Wurkz"
    assert rep.face == 1
    assert rep.village == ""
    assert rep.commune == "បែកចាន"
    assert rep.district == "អង្គស្នួល"
    assert rep.province == "កណ្តាល"
    assert rep.has_status == "Yes"


def test_variants_khmer_colons_aliases_and_topic_fallback():
    text = """
    *Outlet Code*\u200b៖ 9088123
    *Shop Name*： ហាង មាស សុខា
    Phone = 0971234567
    Outlet Type - W/S
    Request: New Install
    Signage: Wall Banner
    Brand: Cambodia Beer
    Faces: 2 faces
    Province: សៀមរាប
    """
    rep = parse_signage_report(text, topic_name="R5-PUK7", sender="NHOV Bunnoeun")
    assert rep is not None
    assert rep.region == "R5"
    assert rep.dealer == "PUK7"
    assert rep.dms_code == "9088123"
    assert rep.outlet_name == "ហាង មាស សុខា"
    assert rep.telephone == "0971234567"
    assert rep.outlet_type == "WS"
    assert rep.request_type == "New Install"
    assert rep.signage_type == "Wall Banner"
    assert rep.face == 2
    assert rep.has_status == "No GPS & Photo"


def test_sample_transcript_no_miss_even_without_gps():
    reports = parse_signage_chat_transcript(SAMPLE_TRANSCRIPT)
    assert len(reports) == 3
    assert [r.dealer for r in reports] == ["CA7", "PUK7", "TAK2"]
    assert reports[0].has_status == "Yes"
    assert reports[1].has_status == "Yes"
    assert reports[2].has_status == "No GPS"
    assert reports[2].region == "R2"


def test_extract_from_messages_albums_and_forwarded_geo():
    t0 = datetime(2026, 11, 17, 5, 15, tzinfo=timezone.utc)
    t1 = datetime(2026, 11, 17, 5, 17, tzinfo=timezone.utc)
    fwd = SimpleNamespace(from_id=SimpleNamespace(user_id=777), from_name="BOEURN POV (R1-CA7)", post_author="")

    # Album of 2 photos where caption is on the first photo and GPS is forwarded 2 mins later
    m1 = SimpleNamespace(
        id=101,
        grouped_id=5001,
        photo=object(),
        media=None,
        geo=None,
        text="DMS Code: 9062967\nOutlet Name: ស្រី នាង\nSignage Type: Banner Signage\nFace: 1",
        date=t0,
        sender_id=999,
        sender=None,
        fwd_from=fwd,
        reply_to=None,
    )
    m2 = SimpleNamespace(
        id=102,
        grouped_id=5001,
        photo=object(),
        media=None,
        geo=None,
        text="",
        date=t0,
        sender_id=999,
        sender=None,
        fwd_from=fwd,
        reply_to=None,
    )
    m_geo = SimpleNamespace(
        id=103,
        grouped_id=None,
        photo=None,
        media=None,
        geo=SimpleNamespace(lat=11.5312, long=104.7654),
        text="",
        date=t1,
        sender_id=999,
        sender=None,
        fwd_from=fwd,
        reply_to=None,
    )
    dialog = SimpleNamespace(id=-100999000111, entity=SimpleNamespace(id=999000111, username=""))

    reports = asyncio.run(
        _extract_from_messages(
            messages=[m1, m2, m_geo],
            dialog=dialog,
            topic_id=42,
            topic_name="R1-CA7",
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
    assert r.region == "R1"
    assert r.dealer == "CA7"
    assert r.photo_count == 2
    assert r.latitude == 11.5312
    assert r.longitude == 104.7654
    assert r.has_status == "Yes"
    assert r.sender == "BOEURN POV (R1-CA7)"
    assert r.telegram_id == "777"
    assert r.image_url == "https://t.me/c/999000111/42/101"


def test_export_and_merge_roundtrip(tmp_path: Path):
    reports = parse_signage_chat_transcript(SAMPLE_TRANSCRIPT)
    reports[0].telegram_id = ""
    reports[1].telegram_id = "222333444"
    reports[2].telegram_id = "555666777"
    out = tmp_path / "signage.xlsx"
    _, first = export_signage_workbook(reports[:2], out, merge_existing=False)
    assert len(first) == 2

    # Merge 3rd report + duplicate of 1st that now carries a Telegram ID
    upgraded_first = parse_signage_chat_transcript(SAMPLE_TRANSCRIPT)[0]
    upgraded_first.telegram_id = "111222333"
    _, merged = export_signage_workbook([upgraded_first, reports[2]], out, merge_existing=True)
    assert len(merged) == 3

    wb = load_workbook(out, data_only=False)
    assert wb.sheetnames == [
        "Signage Summary (R1-R8)",
        "Performance by District",
        "Deployed_Telegram",
    ]
    ws_dep = wb["Deployed_Telegram"]
    assert ws_dep["K2"].value == "Face1"
    assert ws_dep["L2"].value == "Face2"
    assert ws_dep["AC2"].value == "Month"
    assert ws_dep["AD2"].value == "Telegram ID"
    assert ws_dep.auto_filter.ref == "A2:AD5"
    assert ws_dep["K3"].value == 1 and ws_dep["L3"].value == 0
    assert ws_dep["K4"].value == 0 and ws_dep["L4"].value == 1
    assert ws_dep["AD3"].value == "111222333"
    assert ws_dep["AD4"].value == "222333444"
    assert ws_dep["AD5"].value == "555666777"
    assert str(ws_dep["S3"].value).startswith('=HYPERLINK("https://t.me/')

    ws_sum = wb["Signage Summary (R1-R8)"]
    assert ws_sum["E5"].value == "Face1"
    assert ws_sum["F5"].value == "Face2"
    wb.close()

    reloaded = load_signage_reports_from_workbook(out)
    assert len(reloaded) == 3
    assert [r.face for r in reloaded] == [1, 2, 1]
    assert [r.telegram_id for r in reloaded] == ["111222333", "222333444", "555666777"]
    assert len(deduplicate_signage_reports(reloaded)) == 3


def test_topic_overrides_copypasted_region_dealer_and_krt1_aliases():
    # Copy-pasted R7/SNL6 text posted in R1-CA3 topic must resolve to R1-CA3
    copypasted = """
    Region: R7
    Dealer: SNL6
    Outlet Name: NA
    Outlet Type: GT-OFF
    Request Type: New Banner structure
    Signage Type: Banner Structure
    Brand: CMFB
    Face: 1
    Province: PP
    """
    rep_ca3 = parse_signage_report(copypasted, topic_name="R1-CA3", sender="Tun Lina CA3")
    assert rep_ca3 is not None
    assert rep_ca3.region == "R1"
    assert rep_ca3.dealer == "CA3"

    # Variant topic names (slash, dot, or dealer-only) also override copy-pasted text
    rep_slash = parse_signage_report(copypasted, topic_name="R1/CA3")
    assert rep_slash is not None and (rep_slash.region, rep_slash.dealer) == ("R1", "CA3")
    rep_only = parse_signage_report(copypasted, topic_name="CA3")
    assert rep_only is not None and (rep_only.region, rep_only.dealer) == ("R1", "CA3")

    # KRT1 format with plural Villages, typo Communce, Channel Type: Banner Structure, and R6 in sender
    krt1 = """
    * KRT1
    -DMS: 9154759
    -Volume 50 ctns
    - Outlet Name\u00a0: ចែ សុផារ៉ាត
    - Phone Number: 0972782168
    - Channel Type\u00a0\u00a0 : Banner Structure
    - Request Type\u00a0\u00a0 :\u00a0New
    - Size : 2 m ×4 m (
    - Brand:\u00a0Cambodia Sport
    * Address *
    - Villages\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0 : ទួលមនោរម្យ
    - Communce : ក្រគរ
    - District\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0 : ក្រុង ក្រចេះ
    - Province\u00a0\u00a0\u00a0\u00a0 : ក្រចេះ
    -Request Day: 10.12.2026
    * Remark : តម្លើងជាប់ជញ្ជាំង)
    """
    rep_krt1 = parse_signage_report(krt1, topic_name="R7-KRT1", sender="SO: Pech Meas (R6) KRT1")
    assert rep_krt1 is not None
    assert rep_krt1.region == "R7"
    assert rep_krt1.dealer == "KRT1"
    assert rep_krt1.signage_type == "Banner Structure"
    assert rep_krt1.village == "ទួលមនោរម្យ"
    assert rep_krt1.commune == "ក្រគរ"
    assert rep_krt1.district == "ក្រុង ក្រចេះ"
    assert rep_krt1.province == "ក្រចេះ"


def test_real_chat_history_edge_formats():
    # 1. R3-KSM1 size-only caption ("W6m x H3m" / "W4m x H3m")
    assert is_signage_report("W6m x H3m")
    assert is_signage_report("W4m x H3m")
    assert not is_signage_report("wrong group, bong")
    rep_ksm1 = parse_signage_report("W6m x H3m", topic_name="R3-KSM1", photo_count=2, latitude=10.61, longitude=103.52)
    assert rep_ksm1 is not None
    assert (rep_ksm1.region, rep_ksm1.dealer) == ("R3", "KSM1")
    assert rep_ksm1.extra.get("size") == "W6m x H3m"
    assert rep_ksm1.has_status == "Yes"

    # 2. R4-VVG1 short 3-4 line format (with or without DMS)
    vvg1 = "Dealer : VVG1\nOutlet name: ចក់ មុំ\nW 4m X H 2m"
    rep_vvg1 = parse_signage_report(vvg1, topic_name="R4-VVG1")
    assert rep_vvg1 is not None
    assert (rep_vvg1.region, rep_vvg1.dealer, rep_vvg1.outlet_name) == ("R4", "VVG1", "ចក់ មុំ")
    assert rep_vvg1.extra.get("size") == "W 4m X H 2m"

    # 3. Request New + Type: Vertical ShopSign / Banner Structure + Side + Location line
    puk7 = (
        "Request New\nNo\nDealer : PUK7\nName: ហេង សុខសាន្ត\nPhone: 0975745672\n"
        "Type: Banner Structure\nSide: 3m*6m\nBrand: CMFB\n"
        "Location: ភូមិធ្លក ឃុំត្រំាសសរ ស្រុកស្រីស្នំ ខេត្តសៀមរាប"
    )
    rep_puk7 = parse_signage_report(puk7, topic_name="R5-PUK7")
    assert rep_puk7 is not None
    assert rep_puk7.request_type == "New"
    assert rep_puk7.signage_type == "Banner Structure"
    assert rep_puk7.outlet_type == ""
    assert rep_puk7.extra.get("size") == "3m*6m"
    assert (rep_puk7.village, rep_puk7.commune, rep_puk7.district, rep_puk7.province) == (
        "ធ្លក", "ត្រំាសសរ", "ស្រីស្នំ", "សៀមរាប"
    )

    # 4. KTM8 format: Volum.200, Channel Type: Ds, Type: New, Noted, standalone -Banner Strucher
    ktm8 = (
        "* R5- KTM8\n-DMS :9111258\n-Volum.200. ctns\n-Banner Strucher\n"
        "- Outlet Name : គឹម ណារស់\n- Phone Number: 015470520\n"
        "- Channel Type :Ds\n- Type : New\n- Size : 2m*8m\n- Brand: water\n"
        "- Village. សណ្ដាន់\n- District : ប៉ោយប៉ែត Province : បន្ទាយមានជ័យ\nFace2\nNoted: ស្នើថ្មី"
    )
    rep_ktm8 = parse_signage_report(ktm8, topic_name="R5-KTM8")
    assert rep_ktm8 is not None
    assert rep_ktm8.outlet_type == "DS"
    assert rep_ktm8.request_type == "New"
    assert rep_ktm8.signage_type == "Banner Strucher"
    assert rep_ktm8.village == "សណ្ដាន់"
    assert rep_ktm8.district == "ប៉ោយប៉ែត"
    assert rep_ktm8.province == "បន្ទាយមានជ័យ"
    assert rep_ktm8.face == 2
    assert rep_ktm8.remark == "ស្នើថ្មី"


def test_text_only_form_pairs_preceding_album_and_json_export(tmp_path: Path):
    # Live scraper: Hut Ratha sends 2 photos first, then text form 54s later, then GPS 16s later
    t0 = datetime(2026, 12, 11, 7, 37, 57, tzinfo=timezone.utc)
    t1 = datetime(2026, 12, 11, 7, 38, 53, tzinfo=timezone.utc)
    t2 = datetime(2026, 12, 11, 7, 39, 9, tzinfo=timezone.utc)
    p1 = SimpleNamespace(id=1041, grouped_id=9001, photo=object(), media=None, geo=None, text="", date=t0, sender_id=704970323, sender=SimpleNamespace(first_name="Hut Ratha-"), fwd_from=None, reply_to=None)
    p2 = SimpleNamespace(id=1042, grouped_id=9001, photo=object(), media=None, geo=None, text="", date=t0, sender_id=704970323, sender=SimpleNamespace(first_name="Hut Ratha-"), fwd_from=None, reply_to=None)
    txt = SimpleNamespace(
        id=1046, grouped_id=None, photo=None, media=None, geo=None,
        text="* R5- KTM8\n-DMS :\n-Banner Strucher\n- Outlet Name : ណុប ស្រី\n- Request Type : New\n- Size : 2m x 4m",
        date=t1, sender_id=704970323, sender=SimpleNamespace(first_name="Hut Ratha-"), fwd_from=None, reply_to=None,
    )
    geo = SimpleNamespace(id=1047, grouped_id=None, photo=None, media=None, geo=SimpleNamespace(lat=12.531, long=105.145), text="", date=t2, sender_id=704970323, sender=SimpleNamespace(first_name="Hut Ratha-"), fwd_from=None, reply_to=None)
    dialog = SimpleNamespace(id=-1003930011561, entity=SimpleNamespace(id=3930011561, username=""))

    extracted = asyncio.run(
        _extract_from_messages(
            messages=[p1, p2, txt, geo],
            dialog=dialog,
            topic_id=128,
            topic_name="R5-KTM8",
            from_date=None,
            to_date=None,
            tz=timezone.utc,
            client=None,
            sender_cache={},
            geo_resolver=None,
        )
    )
    assert len(extracted) == 1
    assert extracted[0].photo_count == 2
    assert extracted[0].has_status == "Yes"
    assert extracted[0].latitude == 12.531

    # JSON export parser round-trip
    sample_json = {
        "name": "Signage-Structure Wall Banner",
        "id": 3930011561,
        "messages": [
            {"id": 100, "type": "service", "action": "topic_created", "title": "R3-KSM1", "date": "2026-11-18T10:00:00", "date_unixtime": "1794970800"},
            {"id": 388, "type": "message", "date": "2026-11-27T10:00:00", "date_unixtime": "1795748400", "from": "Norn Sophaneth", "from_id": "user762852683", "reply_to_message_id": 100, "photo": "x.jpg", "text": "W6m x H3m"},
            {"id": 389, "type": "message", "date": "2026-11-27T10:00:05", "date_unixtime": "1795748405", "from": "Norn Sophaneth", "from_id": "user762852683", "reply_to_message_id": 388, "location_information": {"latitude": 10.612, "longitude": 103.521}, "text": ""},
        ],
    }
    jf = tmp_path / "result.json"
    jf.write_text(json.dumps(sample_json, ensure_ascii=False), encoding="utf-8")
    parsed = parse_signage_json_export(jf)
    assert len(parsed) == 1
    assert (parsed[0].region, parsed[0].dealer, parsed[0].telegram_id, parsed[0].has_status) == (
        "R3", "KSM1", "762852683", "Yes"
    )
