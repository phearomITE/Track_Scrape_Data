from pathlib import Path

from warehouse.etl.run import QUALITY_CHECKS


ROOT = Path(__file__).resolve().parents[1]
CORE_SQL = (ROOT / "warehouse" / "sql" / "00_banner_core.sql").read_text(
    encoding="utf-8-sig"
).lower()
MART_SQL = (ROOT / "warehouse" / "sql" / "02_banner_only.sql").read_text(
    encoding="utf-8-sig"
).lower()


def test_silver_keeps_sender_username_and_backfills_names():
    assert "add column if not exists sender_username" in CORE_SQL
    assert "with known_identity as" in CORE_SQL
    assert "with bronze_identity as" in CORE_SQL


def test_powerbi_sender_uses_nonblank_fallback_chain():
    wide = MART_SQL.split("create or replace view gold.vw_banner_wide as", 1)[1]
    assert "nullif(trim(form.sender_name),'')" in wide
    assert "nullif(trim(e.employee_name),'')" in wide
    assert "form.sender_username" in wide
    assert "'unknown sender'" in wide


def test_sender_completeness_quality_checks_are_registered():
    assert "banner_sender_identity_required" in QUALITY_CHECKS
    assert "powerbi_sender_not_blank" in QUALITY_CHECKS

