from pathlib import Path
from datetime import datetime, date
import openpyxl
import pytest

from banner_tracker.reporting_period import (
    month_start,
    monthly_filename,
    resolve_monthly_export_range,
    resolve_reporting_range,
)
from banner_tracker.calendar_parser import CalendarReport, deduplicate_calendar_reports
from banner_tracker.calendar_exporter import (
    export_calendar_workbook,
    load_calendar_reports_from_workbook,
)

ROOT = Path(__file__).resolve().parent.parent


def test_calendar_date_mode_single_day():
    report_month = "2026-11"
    date_mode = "single_day"
    selected_day = "2026-11-18"
    date_from = ""
    date_to = ""

    scrape_from, scrape_to = resolve_reporting_range(
        report_month, date_mode, selected_day, date_from, date_to, earliest="2026-11-14"
    )
    assert scrape_from == "2026-11-18"
    assert scrape_to == "2026-11-18"

    export_from, export_to = resolve_monthly_export_range(
        report_month, scrape_to, earliest="2026-11-14"
    )
    assert export_from == "2026-11-14"
    assert export_to == "2026-11-18"

    out_name = monthly_filename("calendar", report_month)
    assert out_name == "CMFB Calendar 2027 Tracking in Nov'26.xlsx"


def test_calendar_date_mode_range():
    report_month = "2026-11"
    date_mode = "range"
    selected_day = ""
    date_from = "2026-11-14"
    date_to = "2026-11-18"

    scrape_from, scrape_to = resolve_reporting_range(
        report_month, date_mode, selected_day, date_from, date_to, earliest="2026-11-14"
    )
    assert scrape_from == "2026-11-14"
    assert scrape_to == "2026-11-18"

    export_from, export_to = resolve_monthly_export_range(
        report_month, scrape_to, earliest="2026-11-14"
    )
    assert export_from == "2026-11-14"
    assert export_to == "2026-11-18"


def test_calendar_export_mtd_retention(tmp_path):
    canonical = ROOT / "exports" / "CMFB_Calendar_2027_Tracking.xlsx"
    template = ROOT / "templates" / "Template_Calendar_Tracking.xlsx"
    assert canonical.is_file(), "Canonical exported file should exist"
    assert template.is_file(), "Template file should exist"

    existing_reports = load_calendar_reports_from_workbook(canonical)
    assert len(existing_reports) > 0

    # Filter to 2026-11-18 reports only (simulating single_day scrape)
    day_18_reports = [
        r for r in existing_reports
        if r.submitted_at and r.submitted_at.date().isoformat() == "2026-11-18"
    ]
    if not day_18_reports:
        for alt_name in ("CMFB Calendar 2027 Tracking in Dec'26.xlsx", "CMFB Calendar 2027 Tracking in Nov'26.xlsx"):
            alt = ROOT / "exports" / alt_name
            if alt.is_file():
                day_18_reports = [
                    r for r in load_calendar_reports_from_workbook(alt)
                    if r.submitted_at and r.submitted_at.date().isoformat() == "2026-11-18"
                ]
                if day_18_reports:
                    break
    assert len(day_18_reports) > 0

    # Seed out_file with an earlier MTD report (2026-11-16)
    from datetime import datetime
    from banner_tracker.calendar_parser import CalendarReport
    out_file = tmp_path / "test_single_day_export.xlsx"
    seed_day_16 = CalendarReport(
        region="R1",
        dealer="CA1",
        outlet_name="Earlier MTD Outlet",
        phone="012345678",
        posm="Calendar 1",
        total_calendar=1,
        latitude=11.664322,
        longitude=104.779886,
        province="Kandal",
        district="Ponhea Lueu",
        has="Yes",
        submitted_at=datetime(2026, 11, 16, 8, 34, 28),
        message_id=326,
        sender_name="Seed Sender",
    )
    export_calendar_workbook(
        template_path=template,
        output_path=out_file,
        reports=[seed_day_16],
        merge_existing=False,
    )

    # Export with single day reports (2026-11-18) and merge_existing=True
    export_calendar_workbook(
        template_path=template,
        output_path=out_file,
        reports=day_18_reports,
        merge_existing=True,
        export_from="2026-11-14",
        export_to="2026-11-18",
    )

    # Verify output preserved month-to-date reports from 2026-11-16
    loaded = load_calendar_reports_from_workbook(out_file)
    dates = set(r.submitted_at.date().isoformat() for r in loaded if r.submitted_at)
    assert "2026-11-16" in dates, "2026-11-16 should be preserved via MTD merge!"
    assert "2026-11-18" in dates, "2026-11-18 should be present in export!"

    # Verify Row 1 upper total
    wb = openpyxl.load_workbook(out_file, data_only=False)
    ws_dep = wb["Deployed_Telegram"]
    assert ws_dep.cell(1, 20).value == "Total"
    assert "=SUBTOTAL(9,U3:U" in str(ws_dep.cell(1, 21).value)

    # Verify Col 11 Image Header & Link
    assert ws_dep.cell(2, 11).value == "Image"
    assert ws_dep.cell(3, 11).value is not None

    # Verify Performance by District has 210 districts
    ws_perf = wb["Performance by District"]
    # 5 header rows, 210 data rows, 1 grand total row -> 216 total rows
    assert ws_perf.max_row == 216
    wb.close()


def test_calendar_cross_month_date_modes():
    # Single day in Dec still exports from campaign start 2026-11-14
    scrape_from, scrape_to = resolve_reporting_range(
        "2026-12", "single_day", "2026-12-01", "", "",
        earliest="2026-11-14", cross_month=True,
    )
    assert (scrape_from, scrape_to) == ("2026-12-01", "2026-12-01")
    export_from, export_to = resolve_monthly_export_range(
        "2026-12", scrape_to, earliest="2026-11-14", cross_month=True,
    )
    assert (export_from, export_to) == ("2026-11-14", "2026-12-01")

    # Cross-month range from Nov into Dec
    r_from, r_to = resolve_reporting_range(
        "2026-12", "range", "", "2026-11-18", "2026-12-02",
        earliest="2026-11-14", cross_month=True,
    )
    assert (r_from, r_to) == ("2026-11-18", "2026-12-02")

    # month_to_date with cross_month=True starts at earliest
    m_from, m_to = resolve_reporting_range(
        "2026-12", "month_to_date", "", "", "",
        earliest="2026-11-14", today=date(2026, 12, 2), cross_month=True,
    )
    assert (m_from, m_to) == ("2026-11-14", "2026-12-02")


def test_calendar_export_cross_month_sibling_merge(tmp_path):
    template = ROOT / "templates" / "Template_Calendar_Tracking.xlsx"
    nov_file = tmp_path / "CMFB Calendar 2027 Tracking in Nov'26.xlsx"
    dec_file = tmp_path / "CMFB Calendar 2027 Tracking in Dec'26.xlsx"

    nov_rep = CalendarReport(
        region="R1", dealer="CA1", outlet_name="Nov Outlet", phone="012345678",
        posm="Calendar 1", total_calendar=1, latitude=11.664322, longitude=104.779886,
        province="Kandal", district="Ponhea Lueu", has="Yes",
        submitted_at=datetime(2026, 11, 29, 9, 0, 0), message_id=9001, sender_name="SO Nov",
    )
    dec_rep = CalendarReport(
        region="R1", dealer="CA2", outlet_name="Dec Outlet", phone="098765432",
        posm="Calendar 1", total_calendar=2, latitude=11.55, longitude=104.92,
        province="Phnom Penh", district="Doun Penh", has="Yes",
        submitted_at=datetime(2026, 12, 1, 10, 0, 0), message_id=9002, sender_name="SO Dec",
    )

    export_calendar_workbook(
        template_path=template, output_path=nov_file, reports=[nov_rep], merge_existing=False,
    )
    export_calendar_workbook(
        template_path=template, output_path=dec_file, reports=[dec_rep],
        merge_existing=True, export_from="2026-11-14", export_to="2026-12-01",
    )

    loaded = load_calendar_reports_from_workbook(dec_file)
    dates = {r.submitted_at.date().isoformat() for r in loaded if r.submitted_at}
    assert "2026-11-29" in dates
    assert "2026-12-01" in dates
