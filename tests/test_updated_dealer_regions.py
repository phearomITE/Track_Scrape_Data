import unittest

from banner_tracker.groups import DEALER_TO_REGION, EXPECTED_DEALERS


class UpdatedDealerRegionTests(unittest.TestCase):
    def test_updated_dealer_region_assignments(self):
        self.assertEqual(DEALER_TO_REGION["KCG4"], "R4")
        self.assertEqual(DEALER_TO_REGION["KRG7"], "R5")
        self.assertEqual(DEALER_TO_REGION["KTL6"], "R4")

    def test_execution_roster_still_has_65_unique_dealers(self):
        dealers = [
            dealer for values in EXPECTED_DEALERS.values() for dealer in values
        ]
        self.assertEqual(len(dealers), 65)
        self.assertEqual(len(set(dealers)), 65)


if __name__ == "__main__":
    unittest.main()
