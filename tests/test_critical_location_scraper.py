"""Tests for CMFB POSM Support Critical Location pipeline."""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import openpyxl

from banner_tracker.commune_priority import (
    PRIORITY_FIRST,
    PRIORITY_NORMAL,
    PRIORITY_SECOND,
    default_commune_priority,
)
from banner_tracker.critical_location_exporter import (
    DEPLOYED_SHEET_NAME,
    SUMMARY_SHEET_NAME,
    UNION_SHEET_NAME,
    build_union_commune_rows,
    export_critical_location_workbook,
    load_critical_location_reports_from_workbook,
)
from banner_tracker.critical_location_parser import (
    CriticalLocationReport,
    is_critical_location_report,
    parse_critical_location_json_export,
    parse_critical_location_report,
)


def test_excludes_chatter_and_accepts_all_real_report_variants():
    # Admin chatter & single-line clarifications must be ignored
    for bad in [
        "Noted",
        "Ok bong",
        "double",
        "why no photos",
        "POSM: Umbrella",
        "Cap 1",
        "Wurkz Cooler Box 2.5L",
        "Vealsbov",
        "A5",
        "បាទបង",
        "POSM_Contract Form.xlsx",
    ]:
        assert not is_critical_location_report(bad), f"Should ignore chatter: {bad!r}"

    # 1. Standard full form with typos
    full_text = (
        "Dealer: CA1\n"
        "Outlet  Name: ហាង ម៉ី ម៉ី\n"
        "Phone: 012345678\n"
        "Outlet Type: R/T\n"
        "Banner Type: \n"
        "POSM: Parasol 01\n"
        "PROGRAME: Critical\n"
        "Emergency Outlet: No\n"
        "Attacking Stock Outlet: No\n"
        "Tour Program Outlet: No\n"
        "Key Wholesa: \n"
        "Water: 5\n"
        "C-Cola: 3\n"
        "Ize PET 300mL: 0\n"
        "Ize PET 1500mL: 0\n"
        "* Product Display: Yes\n"
        "*Remarks Issue: មិនទាន់មានឆ័ត្រ"
    )
    assert is_critical_location_report(full_text)
    lookup = default_commune_priority()
    rep = parse_critical_location_report(
        full_text,
        topic_name="R1_CA1",
        sender_name="MOEUN RATANA",
        telegram_id="621498173",
        message_date="2026-12-18 09:00:00",
        message_id=101,
        latitude=11.517266,
        longitude=104.862429,
        priority_lookup=lookup,
    )
    assert rep is not None
    assert rep.region == "R1"
    assert rep.dealer == "CA1"
    assert rep.outlet_name == "ហាង ម៉ី ម៉ី"
    assert rep.posm == "Parasol 01"
    assert rep.program == "Critical"
    assert rep.product_display == "Yes"
    assert rep.commune == "Chaom Chau 2"
    assert rep.com_code == "120915"
    assert rep.priority_status == PRIORITY_FIRST

    # 2. Short form (TKM2 / CA4 / AVG4)
    short_text = "Dealer: CA4\nOutlet Name: ចែ សុខ\nPhone: 097111222\nOutlet Type: R/T\nPOSM: មួក1"
    assert is_critical_location_report(short_text)
    short_rep = parse_critical_location_report(short_text, priority_lookup=lookup)
    assert short_rep is not None
    assert short_rep.region == "R1"
    assert short_rep.dealer == "CA4"
    assert short_rep.posm == "មួក1"

    # 3. Engagement formats (PMR5 & CA6)
    pmr5_text = (
        "វង់ទី3\n"
        "* Consumer Engagement\n"
        "ភូមិព្រែកតាមាក់ ឃុំព្រែកតាមាក់ ស្រុកខ្សាច់កណ្ដាល ខេត្តកណ្ដាល\n"
        "+Use POSM: Cap 4"
    )
    assert is_critical_location_report(pmr5_text)
    pmr5_rep = parse_critical_location_report(
        pmr5_text, topic_name="R2_PMR5", priority_lookup=lookup
    )
    assert pmr5_rep is not None
    assert pmr5_rep.region == "R2"
    assert pmr5_rep.dealer == "PMR5"
    assert pmr5_rep.posm == "Cap 4"
    assert pmr5_rep.com_code != ""

    ca6_text = (
        "Support Critical Location CA6\n"
        "Engagement\n"
        "Location: ព្រែកប្រា បឹងប្រលឹត វាលស្បូវ ខណ្ឌច្បារអំពៅ\n"
        "បានប្រើ POSM មួក 10 អាវ10"
    )
    assert is_critical_location_report(ca6_text)
    ca6_rep = parse_critical_location_report(
        ca6_text, topic_name="R1_CA6", priority_lookup=lookup
    )
    assert ca6_rep is not None
    assert ca6_rep.region == "R1"
    assert ca6_rep.dealer == "CA6"
    assert ca6_rep.posm == "មួក 10 អាវ10"
    assert ca6_rep.commune != ""
    assert ca6_rep.priority_status in (PRIORITY_FIRST, PRIORITY_SECOND, PRIORITY_NORMAL)


def test_topic_dealer_canonical_region_override():
    lookup = default_commune_priority()
    text = "Dealer: KTL6\nOutlet Name: Test Outlet\nOutlet Type: RT\nPOSM: T-shirt =1"
    rep = parse_critical_location_report(
        text,
        topic_name="R3_KTL6",  # KTL6 moved to R4 in EXPECTED_DEALERS
        priority_lookup=lookup,
    )
    assert rep is not None
    assert rep.dealer == "KTL6"
    assert rep.region == "R4"


def test_union_commune_count_and_exporter_and_merge_existing(tmp_path: Path):
    lookup = default_commune_priority()
    # Pick 4 distinct communes matching user example for CA1: 2 First Priority + 2 Second Priority + 0 Normal
    # Plus 2 outlets inside the SAME First Priority commune to verify union counting (5 reports -> 4 unique communes).
    first_codes = [
        k for k, v in lookup.priority_by_code.items() if v.status == PRIORITY_FIRST
    ][:2]
    second_codes = [
        k for k, v in lookup.priority_by_code.items() if v.status == PRIORITY_SECOND
    ][:2]
    assert len(first_codes) == 2 and len(second_codes) == 2

    def _make(mid: int, dealer: str, outlet: str, code: str, dt: str) -> CriticalLocationReport:
        entry = lookup.priority_by_code[code]
        return CriticalLocationReport(
            region="R1",
            dealer=dealer,
            outlet_name=outlet,
            outlet_type="RT",
            posm="Parasol 1",
            latitude=11.517266,
            longitude=104.862429,
            com_code=code,
            commune=entry.commune_name,
            district=entry.district_name,
            province=entry.province_name,
            priority_status=entry.status,
            grade_commune=entry.grade,
            message_date=dt,
            message_id=mid,
            sender="Tester",
            telegram_id="123456",
            topic_name=f"R1_{dealer}",
            image_url=f"https://t.me/c/4402111118/{mid}",
            has_status="Yes",
        )

    day1_reports = [
        _make(101, "CA1", "Outlet A1", first_codes[0], "2026-12-14 09:00:00"),
        _make(102, "CA1", "Outlet A2 Same Commune", first_codes[0], "2026-12-14 10:00:00"),
        _make(103, "CA1", "Outlet B1", first_codes[1], "2026-12-14 11:00:00"),
        _make(104, "CA1", "Outlet C1", second_codes[0], "2026-12-14 12:00:00"),
    ]
    out_xlsx = tmp_path / "CMFB_POSM_Critical_Location.xlsx"
    export_critical_location_workbook(day1_reports, out_xlsx, merge_existing=False, priority_lookup=lookup)

    # Now export Day 2 with merge_existing=True adding the 4th unique commune (second_codes[1])
    day2_reports = [
        _make(201, "CA1", "Outlet D1", second_codes[1], "2026-12-18 09:30:00"),
    ]
    export_critical_location_workbook(day2_reports, out_xlsx, merge_existing=True, priority_lookup=lookup)

    # Reload via helper to verify MTD preservation (5 total reports, 4 unique communes)
    reloaded = load_critical_location_reports_from_workbook(out_xlsx, priority_lookup=lookup)
    assert len(reloaded) == 5

    union_rows = build_union_commune_rows(reloaded)
    ca1_unions = [r for r in union_rows if r["dealer"] == "CA1"]
    assert len(ca1_unions) == 4
    assert sum(1 for r in ca1_unions if r["priority_status"] == PRIORITY_FIRST) == 2
    assert sum(1 for r in ca1_unions if r["priority_status"] == PRIORITY_SECOND) == 2
    assert sum(1 for r in ca1_unions if r["priority_status"] == PRIORITY_NORMAL) == 0

    wb = openpyxl.load_workbook(out_xlsx, data_only=False)
    try:
        assert SUMMARY_SHEET_NAME in wb.sheetnames
        assert UNION_SHEET_NAME in wb.sheetnames
        assert DEPLOYED_SHEET_NAME in wb.sheetnames

        ws_sum = wb[SUMMARY_SHEET_NAME]
        # Find CA1 row and check live Excel COUNTIFS formulas
        ca1_row = None
        for r in range(5, ws_sum.max_row + 1):
            if ws_sum.cell(row=r, column=2).value == "CA1":
                ca1_row = r
                break
        assert ca1_row is not None
        assert ws_sum.cell(row=ca1_row, column=3).value == f"=SUM(D{ca1_row}:F{ca1_row})"
        assert "COUNTIFS(Unique_Communes!" in str(ws_sum.cell(row=ca1_row, column=4).value)
        assert PRIORITY_FIRST in str(ws_sum.cell(row=ca1_row, column=4).value)
    finally:
        wb.close()


def test_parse_json_export_topics_gps_and_exclusions(tmp_path: Path):
    payload = {
        "name": "POSM Support Critical Location",
        "id": 4402111118,
        "messages": [
            {
                "id": 10,
                "type": "service",
                "action": "topic_created",
                "title": "R1_CA1",
                "date": "2026-01-01T00:00:00",
            },
            {
                "id": 500,
                "type": "message",
                "date": "2026-12-18T08:00:00",
                "from": "Admin",
                "from_id": "user1",
                "reply_to_message_id": 10,
                "text": "Noted",
            },
            {
                "id": 501,
                "type": "message",
                "date": "2026-12-18T08:05:00",
                "from": "MOEUN RATANA",
                "from_id": "user621498173",
                "reply_to_message_id": 10,
                "photo": "(File included)",
                "text": (
                    "Dealer: CA1\n"
                    "Outlet Name: ហាង សុខា\n"
                    "Phone: 012888999\n"
                    "Outlet Type: R/T\n"
                    "POSM: Parasol 1\n"
                    "PROGRAM: Critical"
                ),
            },
            {
                "id": 502,
                "type": "message",
                "date": "2026-12-18T08:05:30",
                "from": "MOEUN RATANA",
                "from_id": "user621498173",
                "reply_to_message_id": 10,
                "location_information": {"latitude": 11.517266, "longitude": 104.862429},
                "text": "",
            },
        ],
    }
    json_file = tmp_path / "result.json"
    json_file.write_text(json.dumps(payload), encoding="utf-8")

    reports = parse_critical_location_json_export(
        json_file, from_date=date(2026, 12, 18), to_date=date(2026, 12, 18)
    )
    assert len(reports) == 1
    r = reports[0]
    assert r.topic_name == "R1_CA1"
    assert r.dealer == "CA1"
    assert r.region == "R1"
    assert r.telegram_id == "621498173"
    assert r.has_status == "Yes"
    assert r.com_code == "120915"
    assert r.commune == "Chaom Chau 2"
    assert r.priority_status == PRIORITY_FIRST
