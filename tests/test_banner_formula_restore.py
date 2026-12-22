import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook
from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.groups import DEALER_TO_REGION

ROOT = Path(__file__).resolve().parents[1]

class BannerFormulaRestoreTests(unittest.TestCase):
    def test_real_october_export_keeps_dealer_region_grand_and_week_formulas(self):
        with tempfile.TemporaryDirectory() as temp:
            db = Database(Path(temp) / 'test.db')
            output = export_excel(db, ROOT / "templates/All Banner Tracking in Oct'26.xlsx",
                                  Path(temp) / 'out.xlsx', '2026-10-01', '2026-10-05')
            wb = load_workbook(output, data_only=False)
            ws = wb['Banner(R1-R8)']
            dealer_rows = [r for r in range(7, ws.max_row + 1)
                           if ws.cell(r, 3).value in DEALER_TO_REGION]
            self.assertEqual(len(dealer_rows), 65)
            headers = {str(ws.cell(6, c).value).strip(): c for c in range(1, ws.max_column+1)}
            brand = headers['CB Lite']
            weeks = [headers[f'W{n}'] for n in range(1,6)]
            for r in dealer_rows:
                for c in [4, 7, 11, 12, 13, brand, headers['Total'], *weeks]:
                    self.assertEqual(ws.cell(r, c).data_type, 'f', ws.cell(r, c).coordinate)
                formula = ws.cell(r, brand).value
                self.assertIn('DATE(2026,10,1)', formula)
                self.assertIn('DATE(2026,10,6)', formula)
                self.assertIn('$V:$V', formula)
                self.assertNotIn('DATE(2026,8', formula)
            total_rows = [r for r in range(7, ws.max_row+1)
                          if str(ws.cell(r,2).value or '').startswith(('TOTAL R', 'GRAND TOTAL'))]
            self.assertEqual(len(total_rows), 9)
            for r in total_rows:
                for c in [4, 7, 13, brand, headers['Total'], *weeks]:
                    self.assertEqual(ws.cell(r,c).data_type, 'f', ws.cell(r,c).coordinate)
            targets = {r[0]:r[1] for r in wb['_Banner_Month_Targets'].iter_rows(min_row=2, values_only=True)}
            self.assertEqual(len(targets),65)
            self.assertEqual(targets["PTM6"],60)
            self.assertEqual(sum(targets.values()),2185)
            self.assertEqual(wb['_Banner_Month_Targets'].sheet_state, 'veryHidden')
            self.assertEqual(ws['B3'].value, 'All Banner Tracking in Oct 2026')
            self.assertEqual(wb.calculation.calcMode,'auto')
            self.assertTrue(wb.calculation.fullCalcOnLoad)
            wb.close()
