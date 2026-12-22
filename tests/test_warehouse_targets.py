import unittest
from tempfile import TemporaryDirectory
from pathlib import Path

from openpyxl import Workbook

from warehouse.etl.targets import (
    discover_target_workbooks,
    read_all_dealer_targets,
    read_dealer_targets,
)


class WarehouseTargetTests(unittest.TestCase):
    def test_uploaded_target_workbook(self):
        path = Path(__file__).resolve().parents[1] / "reference" / "Target_Banner_By_Dealer.xlsx"
        rows = read_dealer_targets(path)
        self.assertEqual(len(rows), 130)
        keyed = {(r["target_month"], r["dealer_code"]): r for r in rows}
        self.assertEqual(keyed[("2026-08-01", "CA1")]["banner_target"], 20)
        self.assertEqual(keyed[("2026-09-01", "CA1")]["banner_target"], 40)
        self.assertEqual(keyed[("2026-09-01", "KRG7")]["region"], "R5")
        self.assertEqual(
            sum(r["banner_target"] for r in rows if r["target_month"] == "2026-09-01"),
            2240,
        )
        self.assertTrue(all(r["region"] and r["banner_target"] >= 0 for r in rows))

        september_by_region = {}
        for row in rows:
            if row["target_month"] == "2026-09-01":
                september_by_region[row["region"]] = (
                    september_by_region.get(row["region"], 0)
                    + row["banner_target"]
                )
        self.assertEqual(september_by_region, {
            "R1": 395, "R2": 390, "R3": 305, "R4": 300,
            "R5": 285, "R6": 185, "R7": 255, "R8": 125,
        })

    def test_total_rows_are_not_loaded(self):
        rows = read_dealer_targets(Path(__file__).resolve().parents[1] / "reference" / "Target_Banner_By_Dealer.xlsx")
        self.assertFalse(any(r["dealer_code"].startswith("TOTAL") for r in rows))

    def test_uploaded_january_july_targets(self):
        path = (
            Path(__file__).resolve().parents[1]
            / "reference"
            / "targets"
            / "Target_Banner_from01-07.xlsx"
        )
        rows = read_dealer_targets(path, default_year=2026)
        self.assertEqual(len(rows), 452)
        totals = {}
        for row in rows:
            totals[row["target_month"]] = (
                totals.get(row["target_month"], 0) + row["banner_target"]
            )
        self.assertEqual(
            totals,
            {
                "2026-01-01": 1545,
                "2026-02-01": 4170,
                "2026-03-01": 1815,
                "2026-04-01": 40,
                "2026-05-01": 5555,
                "2026-06-01": 5680,
                "2026-07-01": 7340,
            },
        )
        april = {
            row["dealer_code"]: row["banner_target"]
            for row in rows
            if row["target_month"] == "2026-04-01"
        }
        self.assertEqual(april["TPG2"], 40)
        self.assertEqual(april["CA1"], 0)
        self.assertTrue(all(row["region"] for row in rows))

    def test_all_bundled_targets_cover_january_to_november(self):
        root = Path(__file__).resolve().parents[1]
        paths = discover_target_workbooks(
            root / "reference" / "Target_Banner_By_Dealer.xlsx",
            root / "reference" / "targets",
        )
        rows = read_all_dealer_targets(paths, default_year=2026)
        self.assertEqual(len(rows), 712)
        self.assertEqual(
            sorted({row["target_month"] for row in rows}),
            [f"2026-{month:02d}-01" for month in range(1, 12)],
        )
        self.assertEqual(sum(row["banner_target"] for row in rows), 34245)

    def test_history_directory_adds_january_to_july_without_losing_later_months(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            primary = root / "current.xlsx"
            history = root / "targets"
            history.mkdir()

            def save(path, month, value):
                workbook = Workbook()
                sheet = workbook.active
                sheet.title = f"Target_{month:02d}-2026"
                sheet.append(["Region", "Dealer", "TG"])
                sheet.append(["R1", "CA1", value])
                workbook.save(path)

            save(primary, 8, 80)
            for month in range(1, 8):
                save(history / f"target_{month:02d}.xlsx", month, month * 10)

            workbooks = discover_target_workbooks(primary, history)
            rows = read_all_dealer_targets(workbooks)

            self.assertEqual(len(rows), 8)
            keyed = {(row["target_month"], row["dealer_code"]): row for row in rows}
            self.assertEqual(keyed[("2026-01-01", "CA1")]["banner_target"], 10)
            self.assertEqual(keyed[("2026-08-01", "CA1")]["banner_target"], 80)

    def test_conflicting_duplicate_target_is_rejected(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            paths = []
            for filename, value in (("one.xlsx", 10), ("two.xlsx", 11)):
                path = root / filename
                workbook = Workbook()
                sheet = workbook.active
                sheet.title = "Target_01-2026"
                sheet.append(["Region", "Dealer", "TG"])
                sheet.append(["R1", "CA1", value])
                workbook.save(path)
                paths.append(path)
            with self.assertRaisesRegex(ValueError, "Conflicting target"):
                read_all_dealer_targets(paths)


if __name__ == "__main__":
    unittest.main()
