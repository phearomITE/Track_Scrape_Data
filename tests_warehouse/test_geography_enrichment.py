from pathlib import Path

from banner_tracker.commune import CommuneResolver
from warehouse.etl.geography import (
    UNKNOWN_COMMUNE,
    UNKNOWN_DISTRICT,
    UNKNOWN_PROVINCE,
)


ROOT = Path(__file__).resolve().parents[1]
CORE_SQL = (ROOT / "warehouse" / "sql" / "00_banner_core.sql").read_text(
    encoding="utf-8-sig"
)
MART_SQL = (ROOT / "warehouse" / "sql" / "02_banner_only.sql").read_text(
    encoding="utf-8-sig"
)
DOCKERFILE = (ROOT / "warehouse" / "Dockerfile").read_text(encoding="utf-8")


def test_bundled_boundary_resolves_all_three_administrative_levels():
    resolver = CommuneResolver(
        ROOT / "reference" / "CambodiaCommuneBoundaries.geojson"
    )
    resolved = resolver.resolve(11.5625, 104.9160)
    assert resolved is not None
    assert resolved.province
    assert resolved.district
    assert resolved.name


def test_coordinate_cache_and_powerbi_columns_are_declared():
    assert "silver.coordinate_geography" in CORE_SQL
    wide = MART_SQL.split("CREATE OR REPLACE VIEW gold.vw_banner_wide AS", 1)[1]
    assert 'coalesce(admin.province_name,geo.province) AS "Province"' in wide
    assert 'coalesce(admin.district_name,geo.district) AS "District"' in wide
    assert 'coalesce(admin.commune_name,geo.commune) AS "Commune"' in wide
    assert 'geo.commune_code AS "Commune Code"' in wide
    assert "LEFT JOIN silver.coordinate_geography geo" in wide


def test_unresolved_coordinate_labels_are_never_blank():
    assert UNKNOWN_PROVINCE
    assert UNKNOWN_DISTRICT
    assert UNKNOWN_COMMUNE


def test_etl_docker_image_contains_offline_geography_resolver():
    assert "banner_tracker/commune.py" in DOCKERFILE
    assert "banner_tracker/__init__.py" in DOCKERFILE
