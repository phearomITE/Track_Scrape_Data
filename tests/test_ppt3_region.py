from pathlib import Path
import sqlite3

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.groups import EXPECTED_DEALERS, EXPECTED_REGION_DEALERS


PROJECT_ROOT = Path(__file__).resolve().parents[1]
WORKBOOKS = [
    PROJECT_ROOT / "templates" / "All Banner Tracking in Aug'26.xlsx",
]


def test_ppt3_is_assigned_to_r5_only():
    assert "PPT3" not in EXPECTED_DEALERS["R4"]
    assert "PPT3" in EXPECTED_DEALERS["R5"]
    assert len(EXPECTED_REGION_DEALERS) == 65


def test_approved_workbooks_place_ppt3_in_r5():
    for workbook in WORKBOOKS:
        wb_values = load_workbook(workbook, read_only=True, data_only=True)
        deployed = wb_values["Deployed_Telegram"]
        header_row = next(
            row
            for row in range(1, 12)
            if deployed.cell(row, 2).value == "Region"
            and deployed.cell(row, 3).value == "Dealer"
        )
        headers = {
            deployed.cell(header_row, column).value: column
            for column in range(1, deployed.max_column + 1)
            if deployed.cell(header_row, column).value
        }
        ppt3_rows = [
            row
            for row in deployed.iter_rows(min_row=header_row + 1, values_only=True)
            if row[headers["Dealer"] - 1] == "PPT3"
        ]
        assert ppt3_rows
        assert {row[headers["Region"] - 1] for row in ppt3_rows} == {"R5"}
        wb_values.close()

        wb_formulas = load_workbook(workbook, read_only=True, data_only=False)
        summary = wb_formulas["Banner(R1-R8)"]
        dealer_rows = {
            summary.cell(row, 3).value: row
            for row in range(1, summary.max_row + 1)
            if summary.cell(row, 3).value
        }
        assert dealer_rows["PPT3"] == 57
        assert summary["B51"].value == "TOTAL R4"
        assert summary["B52"].value == "R5"
        assert summary["B60"].value == "TOTAL R5"
        assert summary["D51"].value == "=SUM(D44:D50)"
        assert summary["D60"].value == "=SUM(D52:D59)"
        assert "D51" in summary["D81"].value
        wb_formulas.close()


def test_existing_database_ppt3_rows_are_migrated_to_r5(tmp_path):
    database_path = tmp_path / "ppt3_migration.db"
    db = Database(database_path)
    with db.connect() as con:
        con.execute(
            """INSERT INTO telegram_groups
               (group_id,group_name,region,dealer,is_active,discovered_at)
               VALUES(1,'R5-PPT3 Execution Excellent','R4','PPT3',1,'2026-08-20')"""
        )
    Database(database_path)
    with sqlite3.connect(database_path) as con:
        assert con.execute(
            "SELECT region FROM telegram_groups WHERE dealer='PPT3'"
        ).fetchone()[0] == "R5"
