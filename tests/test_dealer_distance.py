"""Tests for Factory to 65 Dealers roadway distance calculator."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from dealer_distance_calculator import (
    DEFAULT_DEALERS_CSV,
    DEFAULT_FACTORY_LAT,
    DEFAULT_FACTORY_LON,
    calculate_dealer_routes,
    export_distance_excel,
    export_roadway_map_html,
    format_duration,
    haversine_km,
    load_dealer_locations,
)


def test_load_all_65_unique_dealers_from_reference_csv():
    unique_locs, all_locs = load_dealer_locations(DEFAULT_DEALERS_CSV)
    assert len(all_locs) == 69
    assert len(unique_locs) == 65
    dealers = {d.dealer for d in unique_locs}
    assert {"CA1", "CA3", "TAK2", "KRT1", "MDK2", "SRA5", "VVG1", "AVG4", "RTK4"} <= dealers
    # Duplicate entries keep the latest row (e.g. KRT1 R7, MDK2 R7)
    by_code = {d.dealer: d for d in unique_locs}
    assert by_code["KRT1"].region == "R7"
    assert abs(by_code["KRT1"].latitude - 12.4078542) < 1e-6
    assert by_code["MDK2"].region == "R7"
    assert abs(by_code["MDK2"].latitude - 13.077513) < 1e-6


def test_offline_fallback_excel_and_html_export(tmp_path: Path):
    unique_locs, all_locs = load_dealer_locations(DEFAULT_DEALERS_CSV)
    sample_unique = unique_locs[:5]
    sample_all = all_locs[:7]

    routes_u = calculate_dealer_routes(
        sample_unique,
        origin_lat=DEFAULT_FACTORY_LAT,
        origin_lon=DEFAULT_FACTORY_LON,
        cache_path=None,
        delay_seconds=0.0,
        use_osrm=False,
    )
    routes_a = calculate_dealer_routes(
        sample_all,
        origin_lat=DEFAULT_FACTORY_LAT,
        origin_lon=DEFAULT_FACTORY_LON,
        cache_path=None,
        delay_seconds=0.0,
        use_osrm=False,
    )
    assert len(routes_u) == 5
    assert all(r.straight_km > 0 for r in routes_u)
    assert format_duration(135) == "2h 15m"
    assert haversine_km(11.49108, 104.897841, 11.47048, 104.897657) < 3.0

    excel_out = export_distance_excel(routes_u, routes_a, tmp_path / "dist.xlsx")
    wb = load_workbook(excel_out, data_only=False)
    assert wb.sheetnames == ["Factory to 65 Dealers", "Summary by Region", "All 7 Input Rows"]
    ws = wb["Factory to 65 Dealers"]
    assert ws["G4"].value == "Roadway Distance (km)"
    assert str(ws["M5"].value).startswith('=HYPERLINK("https://www.google.com/maps/dir/')
    wb.close()

    map_out = export_roadway_map_html(routes_u, tmp_path / "map.html")
    html = map_out.read_text(encoding="utf-8")
    assert "leaflet" in html.lower()
    assert sample_unique[0].dealer in html
