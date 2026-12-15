from pathlib import Path

from warehouse.etl.geography import read_location_hierarchy


ROOT = Path(__file__).resolve().parents[1]


def test_location_workbook_control_totals_and_keys():
    rows = read_location_hierarchy(ROOT / "reference" / "Location_All.xlsx")
    assert len(rows) == 1652
    assert len({row["province_code"] for row in rows}) == 25
    assert len({row["district_code"] for row in rows}) == 210
    assert len({row["commune_code"] for row in rows}) == 1652
    assert len({row["dealer_code"] for row in rows}) == 65
    assert len({row["region"] for row in rows}) == 8
    assert all(row["commune_code"].startswith("KH") for row in rows)
