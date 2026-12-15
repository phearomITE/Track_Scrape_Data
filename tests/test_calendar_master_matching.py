"""Unit tests for Calendar Master Outlet Matching (30m GPS boundary + multi-rule matching)."""
from datetime import datetime
from pathlib import Path
import openpyxl

from banner_tracker.calendar_master_matcher import (
    MasterOutlet,
    MasterOutletIndex,
    haversine_meters,
    normalize_name,
    normalize_phone_tokens,
)
from banner_tracker.calendar_parser import CalendarReport
from banner_tracker.calendar_exporter import export_calendar_workbook


def _sample_master(
    code: str = "9001001",
    name: str = "Sok Khim",
    phone: str = "855979963888",
    lat: float = 11.817717,
    lon: float = 104.741766,
    pro: str = "Kampong Speu",
    dis: str = "Odongk Maechay",
) -> MasterOutlet:
    from banner_tracker.calendar_master_matcher import normalize_geo_name
    return MasterOutlet(
        region="R1",
        dealer="CA1",
        outlet_code=code,
        outlet_name=name,
        phone_number=phone,
        latitude=lat,
        longitude=lon,
        status="Hub& Tour& WS",
        com_code="50901",
        pro_name=pro,
        dis_code="509",
        dis_name=dis,
        com_name="Veang Chas",
        name_norm=normalize_name(name),
        phone_tokens=normalize_phone_tokens(phone),
        pro_norm=normalize_geo_name(pro),
        dis_norm=normalize_geo_name(dis),
    )


def test_gps_30m_boundary_match_and_reject():
    """Verify 30m GPS boundary matches within 30m and rejects outside 30m when phone/name differ."""
    master = _sample_master(lat=11.550000, lon=104.900000, name="Master Shop", phone="85512000001")
    index = MasterOutletIndex([master])

    # ~11m north (0.0001 deg lat ~= 11.1m) -> should MATCH within 30m
    near_report = CalendarReport(
        dealer="CA1",
        outlet_name="Different Khmer Name",
        phone="099999999",
        latitude=11.550100,
        longitude=104.900000,
        province="Kampong Speu",
        district="Odongk Maechay",
    )
    res_near = index.match_report(near_report, gps_boundary_m=30.0)
    assert res_near.matched is True
    assert res_near.gps_within_boundary is True
    assert res_near.distance_m is not None and res_near.distance_m <= 30.0
    assert res_near.master.outlet_code == "9001001"

    # ~55m north (0.0005 deg lat ~= 55.6m) -> should NOT match (>30m, different phone/name)
    far_report = CalendarReport(
        dealer="CA1",
        outlet_name="Other Shop",
        phone="099999999",
        latitude=11.550500,
        longitude=104.900000,
        province="Kampong Speu",
        district="Odongk Maechay",
    )
    res_far = index.match_report(far_report, gps_boundary_m=30.0)
    assert res_far.matched is False
    assert res_far.gps_within_boundary is False


def test_phone_and_name_pro_dis_matching():
    """Verify Cambodia phone normalization (+855 / 0) and Outlet Name + PRO_Name + DIS_Name matching."""
    master = _sample_master(
        code="9002002",
        name="Phol Sokhim",
        phone="85512345678",
        lat=11.651936,
        lon=104.914033,
        pro="Phnom Penh",
        dis="Chraoy Chongvar",
    )
    index = MasterOutletIndex([master])

    # Match by normalized phone (012345678 == 85512345678) + tolerant district spelling
    rep_phone = CalendarReport(
        dealer="CA8",
        outlet_name="Phol Sokhim",
        phone="012 345 678",
        latitude=11.651950,
        longitude=104.914040,
        province="Phnom Penh",
        district="Chrouy Changvar",
    )
    res = index.match_report(rep_phone, gps_boundary_m=30.0)
    assert res.matched is True
    assert res.gps_within_boundary is True
    assert res.phone_match is True
    assert res.name_match is True
    assert res.pro_dis_match is True


def test_matching_outlet_sheet_export(tmp_path: Path):
    """Verify 'Matching Outlet' sheet is created with KPI formulas, headers, and matched master data."""
    template_path = Path("templates/Template_Calendar_Tracking.xlsx")
    out_path = tmp_path / "calendar_matching_test.xlsx"

    sample_reports = [
        CalendarReport(
            region="R1",
            dealer="CA5",
            outlet_name="Tang Dy",
            phone="012799603",
            latitude=11.575740,
            longitude=104.900415,
            province="Phnom Penh",
            district="Tuol Kouk",
            has="Yes",
            submitted_at=datetime(2026, 11, 18, 9, 0, 0),
            message_id=409,
            group_id=-1003952088652,
            sender_name="Test Sender",
            total_calendar=1,
        ),
        CalendarReport(
            region="R1",
            dealer="CA1",
            outlet_name="Unlisted Test Outlet XYZ",
            phone="099000111",
            latitude=10.000001,
            longitude=103.000001,
            province="Kampot",
            district="Chhuk",
            has="Yes",
            submitted_at=datetime(2026, 11, 18, 9, 5, 0),
            message_id=410,
            group_id=-1003952088652,
            sender_name="Test Sender",
            total_calendar=1,
        ),
    ]

    export_calendar_workbook(
        template_path=template_path,
        output_path=out_path,
        reports=sample_reports,
        merge_existing=False,
        gps_boundary_m=30.0,
    )

    wb = openpyxl.load_workbook(out_path, data_only=False)
    assert "Matching Outlet" in wb.sheetnames
    ws = wb["Matching Outlet"]

    # KPI formulas present
    assert ws["A5"].value > 18000  # Master outlet count from reference/calendar_master_outlets
    assert "=COUNTA(" in str(ws["C5"].value)
    assert '=COUNTIF(' in str(ws["E5"].value)
    assert "=IFERROR(" in str(ws["I5"].value)

    # Row 8 headers
    assert ws.cell(8, 4).value == "Outlet Name"
    assert ws.cell(8, 5).value == "Phone Number"
    assert ws.cell(8, 6).value == "Latitude"
    assert ws.cell(8, 7).value == "Longtitude"
    assert ws.cell(8, 8).value == "PRO_Name"
    assert ws.cell(8, 9).value == "DIS_Name"
    assert ws.cell(8, 12).value == "Match Status"
    assert ws.cell(8, 14).value == "GPS <= 30m"

    # Row 9 should be Matched (Tang Dy is in R1_Outlet.xlsx within 30m)
    assert ws.cell(9, 12).value == "Matched"
    assert ws.cell(9, 14).value == "Yes"
    assert ws.cell(9, 21).value != ""  # Master Outlet Code populated

    # Row 10 should be Unmatched
    assert ws.cell(10, 12).value == "Unmatched"
    wb.close()
