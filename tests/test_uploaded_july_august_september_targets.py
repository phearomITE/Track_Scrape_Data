import unittest
from pathlib import Path
from banner_tracker.exporter import _monthly_dealer_targets
from warehouse.etl.targets import discover_target_workbooks, read_all_dealer_targets, read_dealer_targets

ROOT = Path(__file__).resolve().parents[1]


class UploadedMonthlyTargetTests(unittest.TestCase):
    def test_all_dealer_targets_match_shared_csv_sources(self):
        rows = read_all_dealer_targets(discover_target_workbooks(
            ROOT / 'reference/Target_Banner_By_Dealer.xlsx', ROOT / 'reference/targets'))
        for month, total in [(7, 7340), (8, 1560), (9, 2240)]:
            csv_rows = read_dealer_targets(ROOT / f'reference/targets/Target_{month:02d}-2026.csv')
            expected = {r['dealer_code']: r['banner_target'] for r in csv_rows}
            warehouse = {r['dealer_code']: r['banner_target'] for r in rows if r['target_month'] == f'2026-{month:02d}-01'}
            self.assertEqual(len(expected), 65)
            self.assertEqual(sum(expected.values()), total)
            self.assertEqual(warehouse, expected)
            self.assertEqual(_monthly_dealer_targets(None, f'2026-{month:02d}-28'), expected)

