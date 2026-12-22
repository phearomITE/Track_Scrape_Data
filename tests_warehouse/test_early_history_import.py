from collections import Counter
from pathlib import Path

from warehouse.etl.historical_excel import read_banner_history_archive
from warehouse.etl.run import QUALITY_CHECKS


ROOT = Path(__file__).resolve().parents[1]
ARCHIVE = ROOT / "reference" / "01-07.Banner_26.zip"
CORE_SQL = (ROOT / "warehouse" / "sql" / "00_banner_core.sql").read_text(
    encoding="utf-8-sig"
).lower()


def test_january_july_archive_control_totals_and_keys():
    forms, details = read_banner_history_archive(ARCHIVE)
    assert len(forms) == 11288
    assert len(details) == 11904
    assert sum(row["quantity"] for row in details) == 11965
    assert len({(row["group_id"], row["message_id"]) for row in forms}) == len(forms)
    assert all(row["latitude"] is not None and row["longitude"] is not None for row in forms)
    assert all(row["sender_name"] == "Historical Sender Unavailable" for row in forms)


def test_january_july_monthly_form_counts():
    forms, _details = read_banner_history_archive(ARCHIVE)
    counts = Counter(row["submitted_at"][5:7] for row in forms)
    assert counts == {
        "01": 1473, "02": 1528, "03": 1666, "04": 765,
        "05": 1533, "06": 1503, "07": 2820,
    }


def test_historical_sources_replace_overlapping_live_period():
    assert "clean_jan_jul_banner_forms" in CORE_SQL
    assert "clean_jan_jul_banner_details" in CORE_SQL
    assert "between date '2026-01-01' and date '2026-08-31'" in CORE_SQL
    assert "not between timestamp '2026-01-01 00:00:00'" in CORE_SQL


def test_history_quality_controls_are_registered():
    assert "jan_jul_history_form_count" in QUALITY_CHECKS
    assert "jan_jul_history_detail_control" in QUALITY_CHECKS
    assert "jan_jul_month_coverage" in QUALITY_CHECKS
