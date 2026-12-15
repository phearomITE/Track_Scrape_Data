from __future__ import annotations

from pathlib import Path

from sqlalchemy import text
from sqlalchemy.engine import Engine
from openpyxl import load_workbook

from banner_tracker.commune import CommuneResolver


UNKNOWN_PROVINCE = "Outside Cambodia"
UNKNOWN_DISTRICT = "Unknown District"
UNKNOWN_COMMUNE = "Unknown Commune"


def _admin_code(value, width: int) -> str:
    """Return codes compatible with GeoJSON ADM*_PCODE values."""
    if value is None or str(value).strip() == "":
        raise ValueError("Blank Cambodia administrative code")
    try:
        digits = str(int(float(value)))
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Invalid Cambodia administrative code: {value!r}") from exc
    return "KH" + digits.zfill(width)


def read_location_hierarchy(workbook: Path) -> list[dict]:
    """Read and validate Location_All.xlsx at one-row-per-commune grain."""
    if not workbook.exists():
        raise FileNotFoundError("Location hierarchy workbook is missing: " + str(workbook))
    book = load_workbook(workbook, read_only=True, data_only=True)
    sheet = book[book.sheetnames[0]]
    header = [str(value).strip() if value is not None else "" for value in next(sheet.iter_rows(values_only=True))]
    expected = ["PRO_Code", "PRO_Name", "DIS_Code", "DIS_Name", "COM_Name", "DEALER", "REGION"]
    if not all(name in header for name in expected):
        raise ValueError("Location_All.xlsx has an unexpected header: " + ", ".join(header))
    rows = []
    seen = set()
    for source_row, values in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        if not any(value is not None and str(value).strip() for value in values):
            continue
        # The source intentionally contains COM_Code twice; column H (index 7)
        # is the hierarchy key used with COM_Name.
        commune_code = _admin_code(values[7], 6)
        if commune_code in seen:
            raise ValueError(f"Duplicate commune code {commune_code} at Excel row {source_row}")
        seen.add(commune_code)
        rows.append({
            "province_code": _admin_code(values[1], 2),
            "province_name": str(values[2]).strip(),
            "province_name_kh": str(values[3]).strip() if values[3] is not None else None,
            "district_code": _admin_code(values[4], 4),
            "district_name": str(values[5]).strip(),
            "district_name_kh": str(values[6]).strip() if values[6] is not None else None,
            "commune_code": commune_code,
            "commune_name": str(values[8]).strip(),
            "commune_name_kh": str(values[9]).strip() if values[9] is not None else None,
            "commune_district_kh": str(values[10]).strip() if values[10] is not None else None,
            "dealer_code": str(values[11]).strip().upper(),
            "region": str(values[12]).strip().upper(),
            "source_row": source_row,
        })
    book.close()
    controls = {
        "provinces": len({row["province_code"] for row in rows}),
        "districts": len({row["district_code"] for row in rows}),
        "communes": len({row["commune_code"] for row in rows}),
    }
    if controls != {"provinces": 25, "districts": 210, "communes": 1652}:
        raise ValueError(f"Location hierarchy control totals failed: {controls}")
    return rows


def refresh_cambodia_admin_geography(engine: Engine, workbook: Path) -> dict[str, int]:
    rows = read_location_hierarchy(workbook)
    statement = text("""
        INSERT INTO silver.cambodia_admin_geography(
          province_code,province_name,province_name_kh,
          district_code,district_name,district_name_kh,
          commune_code,commune_name,commune_name_kh,commune_district_kh,
          dealer_code,region,source_row,source_name,loaded_at)
        VALUES(:province_code,:province_name,:province_name_kh,
          :district_code,:district_name,:district_name_kh,
          :commune_code,:commune_name,:commune_name_kh,:commune_district_kh,
          :dealer_code,:region,:source_row,'Location_All.xlsx',now())
        ON CONFLICT(commune_code) DO UPDATE SET
          province_code=excluded.province_code,province_name=excluded.province_name,
          province_name_kh=excluded.province_name_kh,
          district_code=excluded.district_code,district_name=excluded.district_name,
          district_name_kh=excluded.district_name_kh,
          commune_name=excluded.commune_name,commune_name_kh=excluded.commune_name_kh,
          commune_district_kh=excluded.commune_district_kh,
          dealer_code=excluded.dealer_code,region=excluded.region,
          source_row=excluded.source_row,source_name=excluded.source_name,loaded_at=now()
    """)
    codes = [row["commune_code"] for row in rows]
    with engine.begin() as connection:
        connection.execute(statement, rows)
        connection.execute(
            text("DELETE FROM silver.cambodia_admin_geography WHERE NOT (commune_code = ANY(:codes))"),
            {"codes": codes},
        )
    return {
        "provinces": len({row["province_code"] for row in rows}),
        "districts": len({row["district_code"] for row in rows}),
        "communes": len(rows),
    }


def _resolver() -> CommuneResolver:
    project_root = Path(__file__).resolve().parents[2]
    boundary = project_root / "reference" / "CambodiaCommuneBoundaries.geojson"
    resolver = CommuneResolver(boundary)
    if not resolver.available:
        raise FileNotFoundError(
            "Cambodia commune boundary file is missing or empty: " + str(boundary)
        )
    return resolver


def refresh_coordinate_geography(engine: Engine) -> dict[str, int]:
    """Resolve every uncached Banner coordinate to Province/District/Commune.

    The lookup is fully offline and uses the bundled official Cambodia commune
    polygons. Valid coordinates outside those polygons receive explicit,
    non-blank fallback labels so Power BI never shows blank geography when a
    latitude/longitude pair exists.
    """
    with engine.begin() as connection:
        rows = connection.execute(text("""
            SELECT DISTINCT f.latitude,f.longitude
            FROM silver.banner_form f
            LEFT JOIN silver.coordinate_geography g
              ON g.latitude=f.latitude AND g.longitude=f.longitude
            WHERE f.latitude IS NOT NULL AND f.longitude IS NOT NULL
              AND f.latitude BETWEEN -90 AND 90
              AND f.longitude BETWEEN -180 AND 180
              AND g.latitude IS NULL
            ORDER BY f.latitude,f.longitude
        """)).mappings().all()

    if not rows:
        return {"coordinates": 0, "resolved": 0, "unresolved": 0}

    resolver = _resolver()
    values = []
    resolved_count = 0
    for row in rows:
        latitude = row["latitude"]
        longitude = row["longitude"]
        commune = resolver.resolve(latitude, longitude)
        if commune is None:
            province = UNKNOWN_PROVINCE
            district = UNKNOWN_DISTRICT
            commune_name = UNKNOWN_COMMUNE
            commune_code = None
            status = "OUTSIDE_BOUNDARY"
        else:
            province = commune.province or UNKNOWN_PROVINCE
            district = commune.district or UNKNOWN_DISTRICT
            commune_name = commune.name or UNKNOWN_COMMUNE
            commune_code = commune.code or None
            status = "RESOLVED"
            resolved_count += 1
        values.append({
            "latitude": latitude,
            "longitude": longitude,
            "province": province,
            "district": district,
            "commune": commune_name,
            "commune_code": commune_code,
            "resolution_status": status,
        })

    statement = text("""
        INSERT INTO silver.coordinate_geography(
          latitude,longitude,province,district,commune,commune_code,
          resolution_status,resolved_at)
        VALUES(
          :latitude,:longitude,:province,:district,:commune,:commune_code,
          :resolution_status,now())
        ON CONFLICT(latitude,longitude) DO UPDATE SET
          province=excluded.province,district=excluded.district,
          commune=excluded.commune,commune_code=excluded.commune_code,
          resolution_status=excluded.resolution_status,resolved_at=now()
    """)
    with engine.begin() as connection:
        connection.execute(statement, values)

    return {
        "coordinates": len(values),
        "resolved": resolved_count,
        "unresolved": len(values) - resolved_count,
    }
