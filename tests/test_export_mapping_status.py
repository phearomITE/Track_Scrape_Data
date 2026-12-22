import unittest
from pathlib import Path

from banner_tracker.exporter import _display_item_status, _normalized_mapping, _unified_status
from banner_tracker.parser import BannerNormalizer


ROOT = Path(__file__).resolve().parents[1]


class ExportMappingStatusTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")

    def test_visible_official_mapping(self):
        self.assertEqual(
            _normalized_mapping(self.normalizer, "WZ 1, CBL 1"),
            ("Wurkz=1, CB Lite=1", 2, "MATCHED"),
        )
        self.assertEqual(
            _normalized_mapping(self.normalizer, "Cambodia Sport : 1 and IZE : 1"),
            ("C-Sport=1, IZE=1", 2, "MATCHED"),
        )

    def test_review_and_special_statuses(self):
        self.assertEqual(_normalized_mapping(self.normalizer, "DS"), ("", 0, "NEED_REVIEW"))
        self.assertEqual(
            _normalized_mapping(self.normalizer, "banner concert 3m:2"),
            ("Banner Concert=2", 2, "SPECIAL"),
        )
        self.assertEqual(_display_item_status("OK"), "MATCHED")
        self.assertEqual(_display_item_status("SPECIAL"), "SPECIAL")
        self.assertEqual(_display_item_status("NEED_REVIEW_GENERIC_VALUE"), "NEED_REVIEW")

    def test_only_one_user_facing_status(self):
        self.assertEqual(_unified_status("MATCHED", "OK"), "MATCHED")
        self.assertEqual(_unified_status("SPECIAL", "OK"), "SPECIAL")
        self.assertEqual(_unified_status("NEED_REVIEW", "OK"), "NEED_REVIEW")
        self.assertEqual(_unified_status("MATCHED", "NEED_REVIEW"), "MATCHED")


if __name__ == "__main__":
    unittest.main()
