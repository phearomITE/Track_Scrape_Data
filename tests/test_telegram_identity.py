import unittest

from banner_tracker.telegram_identity import (
    EXCLUDED_TELEGRAM_NAMES,
    excluded_telegram_name,
    is_excluded_telegram_name,
    is_tracked_telegram_name,
    stable_telegram_id,
)


class TelegramIdentityTests(unittest.TestCase):
    def test_exactly_five_guideline_accounts_are_excluded(self):
        self.assertEqual(len(EXCLUDED_TELEGRAM_NAMES), 5)
        for name in EXCLUDED_TELEGRAM_NAMES:
            self.assertTrue(is_excluded_telegram_name(name))
            # Excluded from selected summary outputs, but still captured for
            # All Banner Tracking in Aug'26.
            self.assertTrue(is_tracked_telegram_name(name))

    def test_known_aliases_are_excluded(self):
        aliases = {
            "Sovannvong LOEM": "LOEM Sovannvong",
            "LOEM Sovannvong": "LOEM Sovannvong",
            "Pheak HAV (GPS)": "Pheak HAV ( GPS )",
            "Pheak HAV GPS": "Pheak HAV ( GPS )",
            "@Pheak_GPS": "Pheak HAV ( GPS )",
            "pheak_gps": "Pheak HAV ( GPS )",
            "CH Phy Roun GPS": "CH Phy Roun GPS",
            "Dany.P": "Dany.P",
            "Bo Pisey-CE": "Bo Pisey-CE",
        }
        for alias, canonical in aliases.items():
            self.assertEqual(excluded_telegram_name(alias), canonical)

    def test_normal_users_are_trackable(self):
        for name in ["Tester", "Unknown User", "Dara", "John Doe", "Some New Telegram User"]:
            self.assertFalse(is_excluded_telegram_name(name))
            self.assertTrue(is_tracked_telegram_name(name))

    def test_blank_name_is_not_excluded(self):
        # Blank identity is not one of the five guideline names. The scraper
        # may still decide separately whether the message is a valid report.
        self.assertFalse(is_excluded_telegram_name(""))

    def test_stable_fallback_id_is_nonblank_and_repeatable(self):
        first = stable_telegram_id(None, "Privacy Hidden User", "")
        second = stable_telegram_id(None, " privacy  hidden user ", "")
        self.assertLess(first, 0)
        self.assertEqual(first, second)

    def test_real_telegram_id_is_preserved(self):
        self.assertEqual(stable_telegram_id(123456789, "Any Name", "any"), 123456789)


if __name__ == "__main__":
    unittest.main()
