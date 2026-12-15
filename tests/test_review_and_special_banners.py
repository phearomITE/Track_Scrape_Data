import unittest
from pathlib import Path

from banner_tracker.parser import BannerNormalizer


ROOT = Path(__file__).resolve().parents[1]


class ReviewAndSpecialBannerTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")

    def test_generic_values_need_review(self):
        for raw in ["yes", "1", "DS", "RT", "1 New"]:
            with self.subTest(raw=raw):
                items = self.normalizer.parse(raw)
                self.assertEqual(len(items), 1)
                self.assertEqual(items[0].official_name, "Unrecognized")
                self.assertTrue(items[0].status.startswith("NEED_REVIEW"))

    def test_invalid_old_composite_values_need_review_without_false_brand_count(self):
        cases = [
            "Beer: / Soft Drink: ...... / Water: Vikinkz",
            "Beer../ Soft Drink: Banner / Water: ..........",
            "Beer: / Soft Drink: Wurkz New Banner / Water",
        ]
        for raw in cases:
            with self.subTest(raw=raw):
                items = self.normalizer.parse(raw)
                self.assertTrue(any(item.status.startswith("NEED_REVIEW") for item in items))
                self.assertFalse(any(item.status == "OK" for item in items))

    def test_valid_old_composite_numbers(self):
        items = self.normalizer.parse("Beer:1 / Soft Drink:2 / Water:1")
        result = {(x.official_name, x.status): x.quantity for x in items}
        self.assertEqual(result[("CB Wedding", "OK")], 1)
        self.assertEqual(result[("C-ED", "OK")], 1)
        self.assertEqual(result[("Dazz Zero", "OK")], 1)
        self.assertEqual(result[("Water", "OK")], 1)

    def test_concert_and_theater_are_counted_separately(self):
        cases = {
            "banner concert 3m/banner Theater 3m": {"Banner Concert": 1, "Banner Theater": 1},
            "banner concert 3m": {"Banner Concert": 1},
            "banner concert 4m": {"Banner Concert": 1},
            "banner concert 3m:1": {"Banner Concert": 1},
            "banner concert 3m:2": {"Banner Concert": 2},
            "banner concert 4m:1": {"Banner Concert": 1},
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                items = self.normalizer.parse(raw)
                result = {x.official_name: x.quantity for x in items if x.status == "SPECIAL"}
                self.assertEqual(result, expected)

    def test_repeated_special_banner_keeps_special_status(self):
        items = self.normalizer.parse("banner Theater 3m/banner Theater 4m")
        self.assertEqual(
            [(item.official_name, item.quantity, item.status) for item in items],
            [("Banner Theater", 1, "SPECIAL")],
        )


if __name__ == "__main__":
    unittest.main()
