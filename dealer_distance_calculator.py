"""Calculate roadway driving distance & travel time from Factory to all 65 Dealers.

Uses OSRM (OpenStreetMap road network) for real roadway distance, driving time,
and route geometry, exports a styled Excel workbook, and builds an interactive
HTML roadway map.

Usage:
    python dealer_distance_calculator.py
    python dealer_distance_calculator.py --origin-lat 11.49108 --origin-lon 104.897841
    python dealer_distance_calculator.py --csv reference/dealers_station_locations.csv
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import re
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from banner_tracker.excel_links import set_clickable_link
from banner_tracker.groups import DEALER_TO_REGION

DEFAULT_FACTORY_NAME = "CMFB Factory"
DEFAULT_FACTORY_LAT = 11.49108
DEFAULT_FACTORY_LON = 104.897841
DEFAULT_DEALERS_CSV = Path("reference/dealers_station_locations.csv")
DEFAULT_CACHE_PATH = Path("reference/dealer_routes_cache.json")
DEFAULT_EXCEL_OUT = Path("exports/Factory_to_65_Dealers_Roadway_Distance.xlsx")
DEFAULT_MAP_OUT = Path("exports/Factory_to_65_Dealers_Roadway_Map.html")
OSRM_BASE_URL = "https://router.project-osrm.org/route/v1/driving"

_WKT_POINT_RE = re.compile(r"POINT\s*\(\s*(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s*\)", re.IGNORECASE)

_THIN = Side(style="thin", color="D9D9D9")
_MED_NAVY = Side(style="medium", color="1F4E78")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_BORDER = Border(left=_THIN, right=_THIN, top=_MED_NAVY, bottom=_MED_NAVY)

_FILL_NAVY = PatternFill("solid", fgColor="1F4E78")
_FILL_BLUE = PatternFill("solid", fgColor="2F75B5")
_FILL_GREEN = PatternFill("solid", fgColor="E2EFDA")
_FILL_ZEBRA = PatternFill("solid", fgColor="F5F8FC")
_FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_FONT_SUB = Font(name="Calibri", size=11, bold=True, color="333333")
_FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_FONT_BODY = Font(name="Calibri", size=10, color="000000")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
_FONT_WHITE_BOLD = Font(name="Calibri", size=10, bold=True, color="FFFFFF")


@dataclass
class DealerLocation:
    dealer: str
    region: str
    csv_region: str
    latitude: float
    longitude: float
    row_index: int = 0
    is_duplicate_entry: bool = False


@dataclass
class DealerRouteResult:
    dealer: str
    region: str
    csv_region: str
    latitude: float
    longitude: float
    road_km: float | None = None
    drive_minutes: float | None = None
    straight_km: float = 0.0
    detour_factor: float | None = None
    route_source: str = "OSRM Roadway"
    geometry_latlon: list[list[float]] = field(default_factory=list)
    google_maps_url: str = ""
    note: str = ""


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Great-circle straight-line distance in kilometers."""
    r = 6371.0088
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(max(0.0, min(1.0, a))))


def format_duration(minutes: float | None) -> str:
    if minutes is None:
        return ""
    total_min = int(round(minutes))
    hrs, mins = divmod(total_min, 60)
    if hrs <= 0:
        return f"{mins} min"
    return f"{hrs}h {mins:02d}m"


def google_directions_url(origin_lat: float, origin_lon: float, dest_lat: float, dest_lon: float) -> str:
    return (
        "https://www.google.com/maps/dir/?api=1"
        f"&origin={origin_lat:.6f},{origin_lon:.6f}"
        f"&destination={dest_lat:.6f},{dest_lon:.6f}"
        "&travelmode=driving"
    )


def _parse_lat_lon_from_row(row: dict[str, Any]) -> tuple[float | None, float | None]:
    norm = {str(k or "").strip().casefold(): str(v or "").strip() for k, v in row.items()}
    lat_s = norm.get("latitude") or norm.get("lat") or ""
    lon_s = norm.get("longitude") or norm.get("lon") or norm.get("lng") or ""
    if lat_s and lon_s:
        try:
            return float(lat_s), float(lon_s)
        except ValueError:
            pass
    for key in ("wkt", "wkt_", "description"):
        val = norm.get(key, "")
        m = _WKT_POINT_RE.search(val)
        if m:
            try:
                return float(m.group(2)), float(m.group(1))
            except ValueError:
                pass
    return None, None


def load_dealer_locations(csv_path: str | Path) -> tuple[list[DealerLocation], list[DealerLocation]]:
    """Load dealer locations from CSV.

    Returns:
        (unique_dealers, all_rows)
        unique_dealers keeps the latest/last row when a dealer code appears more than once.
    """
    p = Path(csv_path)
    all_rows: list[DealerLocation] = []
    seen_counts: dict[str, int] = {}

    with p.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for idx, row in enumerate(reader, start=1):
            norm = {str(k or "").strip().casefold(): str(v or "").strip() for k, v in row.items()}
            dealer = (norm.get("name") or norm.get("dealer") or norm.get("dealer_code") or "").strip().upper()
            if not dealer:
                continue
            lat, lon = _parse_lat_lon_from_row(row)
            if lat is None or lon is None:
                continue
            csv_reg = (norm.get("region") or "").strip().upper()
            canonical_reg = DEALER_TO_REGION.get(dealer, csv_reg)
            seen_counts[dealer] = seen_counts.get(dealer, 0) + 1
            all_rows.append(
                DealerLocation(
                    dealer=dealer,
                    region=canonical_reg,
                    csv_region=csv_reg,
                    latitude=lat,
                    longitude=lon,
                    row_index=idx,
                )
            )

    # Mark duplicate dealer codes and keep the latest row per dealer for the 65-dealer table
    latest_by_dealer: dict[str, DealerLocation] = {}
    for loc in all_rows:
        if seen_counts.get(loc.dealer, 0) > 1:
            loc.is_duplicate_entry = True
        latest_by_dealer[loc.dealer] = loc

    unique_dealers = sorted(
        latest_by_dealer.values(),
        key=lambda d: (d.region or "ZZ", d.dealer),
    )
    return unique_dealers, all_rows


def _cache_key(origin_lat: float, origin_lon: float, dest_lat: float, dest_lon: float) -> str:
    return f"{origin_lat:.6f},{origin_lon:.6f}->{dest_lat:.6f},{dest_lon:.6f}"


def query_osrm_route(
    origin_lat: float,
    origin_lon: float,
    dest_lat: float,
    dest_lon: float,
    *,
    timeout: float = 20.0,
    retries: int = 3,
) -> dict[str, Any] | None:
    """Query OSRM driving route between origin and destination."""
    url = (
        f"{OSRM_BASE_URL}/{origin_lon:.6f},{origin_lat:.6f};{dest_lon:.6f},{dest_lat:.6f}"
        "?overview=simplified&geometries=geojson"
    )
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "CMFB-Dealer-Distance-Calculator/1.0"},
    )
    for attempt in range(retries):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                payload = json.loads(resp.read().decode("utf-8"))
            if payload.get("code") == "Ok" and payload.get("routes"):
                route = payload["routes"][0]
                coords_lonlat = route.get("geometry", {}).get("coordinates", []) or []
                coords_latlon = [[round(pt[1], 5), round(pt[0], 5)] for pt in coords_lonlat if len(pt) >= 2]
                return {
                    "distance_m": float(route["distance"]),
                    "duration_s": float(route["duration"]),
                    "geometry_latlon": coords_latlon,
                }
        except (urllib.error.URLError, TimeoutError, ValueError, KeyError):
            if attempt < retries - 1:
                time.sleep(1.0 * (attempt + 1))
    return None


def calculate_dealer_routes(
    locations: list[DealerLocation],
    *,
    origin_lat: float = DEFAULT_FACTORY_LAT,
    origin_lon: float = DEFAULT_FACTORY_LON,
    cache_path: str | Path | None = DEFAULT_CACHE_PATH,
    delay_seconds: float = 0.25,
    use_osrm: bool = True,
) -> list[DealerRouteResult]:
    """Calculate roadway driving distance & time from Factory to each dealer."""
    cache: dict[str, dict[str, Any]] = {}
    cpath = Path(cache_path) if cache_path else None
    if cpath is not None and cpath.is_file():
        try:
            cache = json.loads(cpath.read_text(encoding="utf-8"))
        except Exception:
            cache = {}

    cache_dirty = False
    results: list[DealerRouteResult] = []

    for idx, loc in enumerate(locations, start=1):
        straight = round(haversine_km(origin_lat, origin_lon, loc.latitude, loc.longitude), 2)
        ckey = _cache_key(origin_lat, origin_lon, loc.latitude, loc.longitude)
        osrm_data = cache.get(ckey)

        if osrm_data is None and use_osrm:
            osrm_data = query_osrm_route(origin_lat, origin_lon, loc.latitude, loc.longitude)
            if osrm_data is not None:
                cache[ckey] = osrm_data
                cache_dirty = True
            if delay_seconds > 0 and idx < len(locations):
                time.sleep(delay_seconds)

        if osrm_data is not None:
            road_km = round(float(osrm_data["distance_m"]) / 1000.0, 2)
            drive_min = round(float(osrm_data["duration_s"]) / 60.0, 1)
            detour = round(road_km / straight, 2) if straight > 0 else 1.0
            geom = osrm_data.get("geometry_latlon", [])
            source = "OSRM Roadway"
        else:
            road_km = None
            drive_min = None
            detour = None
            geom = [[origin_lat, origin_lon], [loc.latitude, loc.longitude]]
            source = "Straight-Line (Fallback)"

        note = "Multiple pins in CSV (latest used)" if loc.is_duplicate_entry else ""
        results.append(
            DealerRouteResult(
                dealer=loc.dealer,
                region=loc.region,
                csv_region=loc.csv_region,
                latitude=loc.latitude,
                longitude=loc.longitude,
                road_km=road_km,
                drive_minutes=drive_min,
                straight_km=straight,
                detour_factor=detour,
                route_source=source,
                geometry_latlon=geom,
                google_maps_url=google_directions_url(origin_lat, origin_lon, loc.latitude, loc.longitude),
                note=note,
            )
        )

    if cache_dirty and cpath is not None:
        cpath.parent.mkdir(parents=True, exist_ok=True)
        cpath.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

    return results


def _write_routes_sheet(
    ws: Any,
    title: str,
    subtitle: str,
    routes: list[DealerRouteResult],
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws["A1"] = title
    ws["A1"].font = _FONT_TITLE
    ws["A2"] = subtitle
    ws["A2"].font = _FONT_SUB

    headers = [
        "No",
        "Region (R1-R8)",
        "CSV Region",
        "Dealer",
        "Dealer Lat",
        "Dealer Lon",
        "Roadway Distance (km)",
        "Driving Time (hrs)",
        "Driving Time",
        "Straight-Line (km)",
        "Road Detour Factor",
        "Route Source",
        "Google Maps Route",
        "Note",
    ]
    hdr_row = 4
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=hdr_row, column=col, value=h)
        c.fill = _FILL_NAVY
        c.font = _FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _HDR_BORDER

    start_row = 5
    for idx, r in enumerate(routes, start=1):
        row_num = start_row + idx - 1
        hrs = round(r.drive_minutes / 60.0, 2) if r.drive_minutes is not None else None
        vals = [
            idx,
            r.region,
            r.csv_region,
            r.dealer,
            round(r.latitude, 6),
            round(r.longitude, 6),
            r.road_km,
            hrs,
            format_duration(r.drive_minutes),
            r.straight_km,
            r.detour_factor,
            r.route_source,
            "",
            r.note,
        ]
        for col, v in enumerate(vals, start=1):
            c = ws.cell(row=row_num, column=col, value=v)
            c.font = _FONT_BODY
            c.border = _BORDER
            if col in {1, 2, 3, 4, 9, 12}:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col in {5, 6, 7, 8, 10, 11}:
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(vertical="center")

            if col in {5, 6}:
                c.number_format = "0.000000"
            elif col in {7, 8, 10, 11}:
                c.number_format = "#,##0.00"

            if col == 7 and r.road_km is not None:
                c.fill = _FILL_GREEN
                c.font = _FONT_BOLD
            elif r.route_source != "OSRM Roadway":
                c.fill = _FILL_WARN
            elif idx % 2 == 0:
                c.fill = _FILL_ZEBRA

        if r.google_maps_url:
            try:
                set_clickable_link(ws.cell(row=row_num, column=13), r.google_maps_url, "Open Route")
            except ValueError:
                ws.cell(row=row_num, column=13, value=r.google_maps_url)

    end_row = start_row + len(routes) - 1
    if routes:
        tot_row = end_row + 1
        ws.cell(row=tot_row, column=1, value="TOTAL / AVG")
        ws.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=4)
        ws.cell(row=tot_row, column=7, value=f"=SUM(G{start_row}:G{end_row})").number_format = "#,##0.00"
        ws.cell(row=tot_row, column=8, value=f"=AVERAGE(H{start_row}:H{end_row})").number_format = "#,##0.00"
        ws.cell(row=tot_row, column=10, value=f"=SUM(J{start_row}:J{end_row})").number_format = "#,##0.00"
        ws.cell(row=tot_row, column=11, value=f"=AVERAGE(K{start_row}:K{end_row})").number_format = "#,##0.00"
        for col in range(1, len(headers) + 1):
            c = ws.cell(row=tot_row, column=col)
            c.fill = _FILL_NAVY
            c.font = _FONT_WHITE_BOLD
            c.border = _BORDER
            if col <= 4:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col in {7, 8, 10, 11}:
                c.alignment = Alignment(horizontal="right", vertical="center")

    widths = {
        1: 6, 2: 14, 3: 11, 4: 10, 5: 13, 6: 13, 7: 20, 8: 17, 9: 14, 10: 17, 11: 17, 12: 18, 13: 16, 14: 30
    }
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.auto_filter.ref = f"A{hdr_row}:N{max(hdr_row, end_row)}"
    ws.freeze_panes = "E5"


def _write_region_summary_sheet(wb: Workbook, routes: list[DealerRouteResult]) -> None:
    ws = wb.create_sheet("Summary by Region")
    ws.views.sheetView[0].showGridLines = True
    ws["A1"] = "Roadway Distance Summary by Region (Factory → 65 Dealers)"
    ws["A1"].font = _FONT_TITLE

    headers = [
        "Region",
        "Dealers",
        "Min Road (km)",
        "Avg Road (km)",
        "Max Road (km)",
        "Total Road (km)",
        "Avg Drive Time (hrs)",
        "Nearest Dealer",
        "Farthest Dealer",
    ]
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col, value=h)
        c.fill = _FILL_BLUE
        c.font = _FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _HDR_BORDER

    by_reg: dict[str, list[DealerRouteResult]] = {}
    for r in routes:
        by_reg.setdefault(r.region or "OTHER", []).append(r)

    row_idx = 4
    for reg in sorted(by_reg):
        items = by_reg[reg]
        valid = [x for x in items if x.road_km is not None]
        dists = [x.road_km for x in valid if x.road_km is not None]
        times = [x.drive_minutes / 60.0 for x in valid if x.drive_minutes is not None]
        nearest = min(valid, key=lambda x: x.road_km) if valid else None
        farthest = max(valid, key=lambda x: x.road_km) if valid else None

        vals = [
            reg,
            len(items),
            round(min(dists), 2) if dists else None,
            round(sum(dists) / len(dists), 2) if dists else None,
            round(max(dists), 2) if dists else None,
            round(sum(dists), 2) if dists else None,
            round(sum(times) / len(times), 2) if times else None,
            f"{nearest.dealer} ({nearest.road_km:.1f} km)" if nearest and nearest.road_km is not None else "",
            f"{farthest.dealer} ({farthest.road_km:.1f} km)" if farthest and farthest.road_km is not None else "",
        ]
        for col, v in enumerate(vals, start=1):
            c = ws.cell(row=row_idx, column=col, value=v)
            c.font = _FONT_BODY
            c.border = _BORDER
            if col in {1, 2}:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col in {3, 4, 5, 6, 7}:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00"
            if row_idx % 2 == 0:
                c.fill = _FILL_ZEBRA
        row_idx += 1

    # Grand total row
    ws.cell(row=row_idx, column=1, value="ALL REGIONS")
    ws.cell(row=row_idx, column=2, value=f"=SUM(B4:B{row_idx - 1})").number_format = "#,##0"
    ws.cell(row=row_idx, column=3, value=f"=MIN(C4:C{row_idx - 1})").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=4, value=f"=AVERAGE('Factory to 65 Dealers'!G5:G{4 + len(routes)})").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=5, value=f"=MAX(E4:E{row_idx - 1})").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=6, value=f"=SUM(F4:F{row_idx - 1})").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=7, value=f"=AVERAGE('Factory to 65 Dealers'!H5:H{4 + len(routes)})").number_format = "#,##0.00"
    for col in range(1, len(headers) + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill = _FILL_NAVY
        c.font = _FONT_WHITE_BOLD
        c.border = _BORDER
        if col in {1, 2}:
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif col in {3, 4, 5, 6, 7}:
            c.alignment = Alignment(horizontal="right", vertical="center")

    widths = {1: 14, 2: 10, 3: 15, 4: 15, 5: 15, 6: 16, 7: 20, 8: 22, 9: 22}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A4"


def export_distance_excel(
    unique_routes: list[DealerRouteResult],
    all_routes: list[DealerRouteResult],
    output_path: str | Path,
    *,
    origin_lat: float = DEFAULT_FACTORY_LAT,
    origin_lon: float = DEFAULT_FACTORY_LON,
    origin_name: str = DEFAULT_FACTORY_NAME,
) -> Path:
    """Export styled Excel workbook with 65 unique dealers, regional summary, and all raw rows."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws_main = wb.active
    ws_main.title = "Factory to 65 Dealers"
    _write_routes_sheet(
        ws_main,
        title=f"{origin_name} → All {len(unique_routes)} Dealers (Roadway Distance)",
        subtitle=f"Origin: {origin_name} ({origin_lat:.6f}, {origin_lon:.6f}) | Routing: OpenStreetMap Road Network (OSRM)",
        routes=unique_routes,
    )

    _write_region_summary_sheet(wb, unique_routes)

    if len(all_routes) > len(unique_routes):
        ws_all = wb.create_sheet(f"All {len(all_routes)} Input Rows")
        _write_routes_sheet(
            ws_all,
            title=f"{origin_name} → All {len(all_routes)} Raw CSV Rows (Includes Duplicate Pins)",
            subtitle=f"Origin: {origin_name} ({origin_lat:.6f}, {origin_lon:.6f}) | All rows from input CSV",
            routes=all_routes,
        )

    try:
        wb.save(out)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = out.with_name(f"{out.stem}_updated_{stamp}{out.suffix}")
        wb.save(fallback)
        out = fallback
    return out


def export_roadway_map_html(
    routes: list[DealerRouteResult],
    output_path: str | Path,
    *,
    origin_lat: float = DEFAULT_FACTORY_LAT,
    origin_lon: float = DEFAULT_FACTORY_LON,
    origin_name: str = DEFAULT_FACTORY_NAME,
) -> Path:
    """Generate a self-contained interactive Leaflet roadway map HTML."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    region_colors = {
        "R1": "#e6194b",
        "R2": "#3cb44b",
        "R3": "#4363d8",
        "R4": "#f58231",
        "R5": "#911eb4",
        "R6": "#008080",
        "R7": "#e6be00",
        "R8": "#800000",
    }

    payload = []
    for r in routes:
        payload.append(
            {
                "dealer": r.dealer,
                "region": r.region,
                "lat": r.latitude,
                "lon": r.longitude,
                "road_km": r.road_km,
                "straight_km": r.straight_km,
                "drive_text": format_duration(r.drive_minutes),
                "source": r.route_source,
                "gmaps": r.google_maps_url,
                "color": region_colors.get(r.region, "#555555"),
                "coords": r.geometry_latlon,
            }
        )

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{origin_name} to {len(routes)} Dealers — Roadway Distance Map</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
  body {{ margin: 0; font-family: 'Segoe UI', Calibri, sans-serif; display: flex; height: 100vh; }}
  #sidebar {{ width: 340px; background: #fff; border-right: 1px solid #ddd; display: flex; flex-direction: column; }}
  #header {{ background: #1F4E78; color: #fff; padding: 12px 14px; }}
  #header h2 {{ margin: 0 0 4px 0; font-size: 16px; }}
  #header p {{ margin: 0; font-size: 12px; opacity: 0.9; }}
  #controls {{ padding: 8px 12px; border-bottom: 1px solid #eee; display: flex; gap: 6px; }}
  #search {{ flex: 1; padding: 6px 8px; border: 1px solid #ccc; border-radius: 4px; font-size: 13px; }}
  #regionFilter {{ padding: 6px; border: 1px solid #ccc; border-radius: 4px; font-size: 13px; }}
  #list {{ flex: 1; overflow-y: auto; }}
  .item {{ padding: 8px 12px; border-bottom: 1px solid #f0f0f0; cursor: pointer; display: flex; justify-content: space-between; align-items: center; }}
  .item:hover, .item.active {{ background: #eef5ff; }}
  .badge {{ display: inline-block; padding: 2px 6px; border-radius: 10px; color: #fff; font-size: 11px; font-weight: 600; margin-right: 6px; }}
  .dist {{ font-weight: 700; color: #1F4E78; font-size: 13px; }}
  .sub {{ font-size: 11px; color: #666; }}
  #map {{ flex: 1; }}
</style>
</head>
<body>
<div id="sidebar">
  <div id="header">
    <h2>{origin_name} &rarr; {len(routes)} Dealers</h2>
    <p>Origin: {origin_lat:.5f}, {origin_lon:.5f} (Click any dealer to highlight route)</p>
  </div>
  <div id="controls">
    <input id="search" type="text" placeholder="Search dealer..." />
    <select id="regionFilter"><option value="">All Regions</option></select>
  </div>
  <div id="list"></div>
</div>
<div id="map"></div>
<script>
const ORIGIN = [{origin_lat}, {origin_lon}];
const DATA = {json.dumps(payload, ensure_ascii=False)};

const map = L.map('map').setView([12.4, 104.9], 7);
L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
  maxZoom: 18,
  attribution: '&copy; OpenStreetMap contributors'
}}).addTo(map);

const factoryIcon = L.divIcon({{
  html: '<div style="background:#d90429;color:#fff;width:26px;height:26px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:bold;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,0.4);">F</div>',
  iconSize: [26, 26],
  iconAnchor: [13, 13],
  className: ''
}});
L.marker(ORIGIN, {{icon: factoryIcon}}).addTo(map)
  .bindPopup('<b>{origin_name}</b><br/>Lat: {origin_lat:.6f}<br/>Lon: {origin_lon:.6f}');

const layers = {{}};
const regions = [...new Set(DATA.map(d => d.region))].sort();
const sel = document.getElementById('regionFilter');
regions.forEach(r => {{
  const opt = document.createElement('option');
  opt.value = r;
  opt.textContent = r;
  sel.appendChild(opt);
}});

let activeDealer = null;

DATA.forEach(d => {{
  const line = L.polyline(d.coords, {{
    color: d.color,
    weight: 2.5,
    opacity: 0.45
  }}).addTo(map);

  const marker = L.circleMarker([d.lat, d.lon], {{
    radius: 6,
    fillColor: d.color,
    color: '#fff',
    weight: 1.5,
    fillOpacity: 0.95
  }}).addTo(map);

  const kmText = d.road_km !== null ? d.road_km.toFixed(2) + ' km' : 'N/A';
  const popup = `<b>${{d.region}} - ${{d.dealer}}</b><br/>` +
    `Roadway Distance: <b>${{kmText}}</b><br/>` +
    `Est. Drive Time: <b>${{d.drive_text || 'N/A'}}</b><br/>` +
    `Straight-Line: ${{d.straight_km.toFixed(2)}} km<br/>` +
    `Coords: ${{d.lat.toFixed(5)}}, ${{d.lon.toFixed(5)}}<br/>` +
    `<a href="${{d.gmaps}}" target="_blank">Open in Google Maps</a>`;

  marker.bindPopup(popup);
  line.bindPopup(popup);
  marker.on('click', () => selectDealer(d.dealer, false));
  line.on('click', () => selectDealer(d.dealer, false));
  layers[d.dealer] = {{ line, marker, data: d }};
}});

function selectDealer(code, zoomTo = true) {{
  if (activeDealer && layers[activeDealer]) {{
    layers[activeDealer].line.setStyle({{ weight: 2.5, opacity: 0.45 }});
    layers[activeDealer].marker.setRadius(6);
  }}
  activeDealer = code;
  const obj = layers[code];
  if (!obj) return;
  obj.line.setStyle({{ weight: 6, opacity: 0.98 }}).bringToFront();
  obj.marker.setRadius(9).bringToFront().openPopup();
  if (zoomTo && obj.data.coords.length > 1) {{
    map.fitBounds(obj.line.getBounds(), {{ padding: [40, 40] }});
  }}
  renderList();
}}

function renderList() {{
  const q = document.getElementById('search').value.trim().toLowerCase();
  const reg = sel.value;
  const list = document.getElementById('list');
  list.innerHTML = '';

  DATA.forEach(d => {{
    const visible = (!reg || d.region === reg) && (!q || d.dealer.toLowerCase().includes(q) || d.region.toLowerCase().includes(q));
    if (visible) {{
      if (!map.hasLayer(layers[d.dealer].line)) layers[d.dealer].line.addTo(map);
      if (!map.hasLayer(layers[d.dealer].marker)) layers[d.dealer].marker.addTo(map);
    }} else {{
      if (map.hasLayer(layers[d.dealer].line)) map.removeLayer(layers[d.dealer].line);
      if (map.hasLayer(layers[d.dealer].marker)) map.removeLayer(layers[d.dealer].marker);
      return;
    }}
    const div = document.createElement('div');
    div.className = 'item' + (d.dealer === activeDealer ? ' active' : '');
    const kmText = d.road_km !== null ? d.road_km.toFixed(1) + ' km' : 'N/A';
    div.innerHTML = `
      <div>
        <span class="badge" style="background:${{d.color}}">${{d.region}}</span>
        <b>${{d.dealer}}</b>
        <div class="sub">${{d.drive_text || 'N/A'}} &middot; Direct ${{d.straight_km.toFixed(1)}} km</div>
      </div>
      <div class="dist">${{kmText}}</div>`;
    div.onclick = () => selectDealer(d.dealer, true);
    list.appendChild(div);
  }});
}}

document.getElementById('search').addEventListener('input', renderList);
sel.addEventListener('change', renderList);
renderList();
</script>
</body>
</html>
"""
    out.write_text(html, encoding="utf-8")
    return out


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Calculate roadway distance from Factory to all 65 Dealers.")
    parser.add_argument("--csv", type=str, default=str(DEFAULT_DEALERS_CSV), help="Path to dealers CSV.")
    parser.add_argument("--origin-name", type=str, default=DEFAULT_FACTORY_NAME, help="Factory / origin name.")
    parser.add_argument("--origin-lat", type=float, default=DEFAULT_FACTORY_LAT, help="Factory latitude.")
    parser.add_argument("--origin-lon", type=float, default=DEFAULT_FACTORY_LON, help="Factory longitude.")
    parser.add_argument("--cache", type=str, default=str(DEFAULT_CACHE_PATH), help="Route cache JSON path.")
    parser.add_argument("--output-excel", type=str, default=str(DEFAULT_EXCEL_OUT), help="Output Excel path.")
    parser.add_argument("--output-map", type=str, default=str(DEFAULT_MAP_OUT), help="Output HTML map path.")
    parser.add_argument("--delay", type=float, default=0.25, help="Delay between OSRM requests (seconds).")
    args = parser.parse_args(argv)

    unique_locs, all_locs = load_dealer_locations(args.csv)
    print(f"Loaded {len(unique_locs)} unique dealers ({len(all_locs)} total rows) from {args.csv}")
    print(f"Calculating roadway routes from {args.origin_name} ({args.origin_lat}, {args.origin_lon})...")

    all_routes = calculate_dealer_routes(
        all_locs,
        origin_lat=args.origin_lat,
        origin_lon=args.origin_lon,
        cache_path=args.cache,
        delay_seconds=args.delay,
    )
    # Build unique 65-dealer routes using the already-cached results
    unique_routes = calculate_dealer_routes(
        unique_locs,
        origin_lat=args.origin_lat,
        origin_lon=args.origin_lon,
        cache_path=args.cache,
        delay_seconds=0.0,
    )

    osrm_ok = sum(1 for r in unique_routes if r.route_source == "OSRM Roadway")
    excel_path = export_distance_excel(
        unique_routes,
        all_routes,
        args.output_excel,
        origin_lat=args.origin_lat,
        origin_lon=args.origin_lon,
        origin_name=args.origin_name,
    )
    map_path = export_roadway_map_html(
        unique_routes,
        args.output_map,
        origin_lat=args.origin_lat,
        origin_lon=args.origin_lon,
        origin_name=args.origin_name,
    )
    print(f"Done! OSRM roadway routes: {osrm_ok}/{len(unique_routes)}")
    print(f"Excel exported: {excel_path}")
    print(f"Interactive map exported: {map_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
