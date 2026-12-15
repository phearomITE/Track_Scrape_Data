import unittest
from pathlib import Path

from openpyxl import load_workbook

from banner_tracker.exporter import _apply_sales_counts, _template_sales_counts


class BannerSalesRosterTests(unittest.TestCase):
    def test_september_template_sales_roster_is_authoritative(self):
        root = Path(__file__).resolve().parent.parent
        workbook = load_workbook(
            root / "templates" / "All Banner Tracking in Sep'26.xlsx",
            data_only=False,
        )
        try:
            counts = _template_sales_counts(workbook)
        finally:
            workbook.close()

        self.assertEqual(sum(counts.values()), 173)
        self.assertEqual(counts["CA1"], 3)
        self.assertEqual(counts["CA6"], 2)
        self.assertEqual(counts["SVR4"], 5)
        self.assertEqual(counts.get("SNL6", 0), 0)
        self.assertEqual(counts["SMR5"], 2)

    def test_sales_totals_are_written_without_waiting_for_excel_recalculation(self):
        root = Path(__file__).resolve().parent.parent
        workbook = load_workbook(
            root / "templates" / "All Banner Tracking in Sep'26.xlsx",
            data_only=False,
        )
        try:
            counts = _template_sales_counts(workbook)
            summary = workbook["Banner(R1-R8)"]
            _apply_sales_counts(summary, counts)
            self.assertEqual(summary["H7"].value, 3)
            self.assertEqual(summary["H17"].value, 28)
            self.assertEqual(summary["H30"].value, 30)
            self.assertEqual(summary["H74"].value, 13)
            self.assertEqual(summary["H81"].value, 173)
        finally:
            workbook.close()


if __name__ == "__main__":
    unittest.main()
