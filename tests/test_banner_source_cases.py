import unittest
from pathlib import Path

from banner_tracker.parser import (
    BannerNormalizer,
    is_non_banner_text,
    parse_form,
)


class BannerSourceCaseTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.normalizer = BannerNormalizer(
            Path(__file__).resolve().parents[1]
            / "config"
            / "banner_aliases.json"
        )

    def assert_map(self, raw, expected):
        items = self.normalizer.parse(raw)

        got = {
            item.official_name: item.quantity
            for item in items
            if item.status in {"OK", "SPECIAL"}
        }

        self.assertEqual(got, expected, raw)

    def test_outlet_nam_typo_is_parsed_as_outlet_name(self):
        raw = (
            "Dealer:KCG4\n"
            "Outlet Nam: ម៉ៃ ស៊ីហ្វូដ\n"
            "Phone :0\n"
            "Outlet Type: Horeca\n"
            "Banner Type : CBB 1\n"
            "* Product Display :Yes"
        )

        form = parse_form(raw)

        self.assertIsNotNone(form)
        self.assertEqual(form.outlet_name, "ម៉ៃ ស៊ីហ្វូដ")
        self.assertEqual(form.dealer, "KCG4")

    def test_banner_type_cases_from_reference(self):
        cases = {
            "Banner Exprez 1": {
                "Exprez": 1,
            },
            "Banner water 1": {
                "Water": 1,
            },
            "Banner Exprez Melon 1": {
                "Exprez": 1,
            },
            "Banner water 1, Exprez 1, Sport 1": {
                "Water": 1,
                "Exprez": 1,
                "C-Sport": 1,
            },
            "Banner wurkz 0.8": {
                "Wurkz": 1,
            },
            "Giant ed 1,Giant CBB 1,Dazz 1": {
                "C-ED": 1,
                "CB Black": 1,
                "Dazz": 1,
            },
            "Cam sport 1.8m": {
                "C-Sport": 1,
            },
            "Soft Drink1": {
                "IZE": 1,
            },
            "CBC 4.4 1m,wurkz,1m": {
                "CB 4.4": 1,
                "Wurkz": 1,
            },
            "2x4m/CBC and Water2": {
                "CBC": 1,
                "Water": 2,
            },
            "CB Water 1m": {
                "CBC": 1,
                "Water": 1,
            },
            "CB cola 1m / Water 1m": {
                "C-Cola": 1,
                "Water": 1,
            },
            "Wurkz 1m/ Exprez 1m": {
                "Wurkz": 1,
                "Exprez": 1,
            },
        }

        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assert_map(raw, expected)

    def test_c_coca_maps_to_c_cola(self):
        cases = {
            "C Coca 1": {
                "C-Cola": 1,
            },
            "C-Coca 1": {
                "C-Cola": 1,
            },
            "C.Coca 1": {
                "C-Cola": 1,
            },
            "CCoca 1": {
                "C-Cola": 1,
            },
            "C Coca 2": {
                "C-Cola": 2,
            },
            "Banner C Coca 1": {
                "C-Cola": 1,
            },
            "C Coca 1m": {
                "C-Cola": 1,
            },
            "C Coca 0.8m": {
                "C-Cola": 1,
            },
            "C Coca 1 / Water 1": {
                "C-Cola": 1,
                "Water": 1,
            },
        }

        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assert_map(raw, expected)

    def test_wurkz_volleyball_cup_is_not_banner(self):
        cases = {
            "Wurkz Special Volleyball cup": {},
            "Wurkz Special volleyball cup 1": {},
            "WURKZ SPECIAL VOLLEYBALL CUP": {},
            " Wurkz   Special   Volleyball   cup ": {},
            "Wurkz\u00a0Special\u00a0Volleyball\u00a0cup": {},
            "Wurkz Special Volleyball Cup: 1": {},
        }

        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertTrue(is_non_banner_text(raw))
                self.assert_map(raw, expected)

    def test_normal_wurkz_still_counts(self):
        cases = {
            "Wurkz": {
                "Wurkz": 1,
            },
            "Wurkz 1": {
                "Wurkz": 1,
            },
            "Wurkz 1m": {
                "Wurkz": 1,
            },
            "Wurkz 2": {
                "Wurkz": 2,
            },
            "Sport,Wurkz 1m": {
                "C-Sport": 1,
                "Wurkz": 1,
            },
        }

        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertFalse(is_non_banner_text(raw))
                self.assert_map(raw, expected)

    def test_event_banner_cases(self):
        self.assert_map(
            "banner concert 3m:2",
            {
                "Banner Concert": 2,
            },
        )

        self.assert_map(
            "banner concert 4m:1",
            {
                "Banner Concert": 1,
            },
        )

        self.assert_map(
            "banner concert 3m/banner Theater 3m",
            {
                "Banner Concert": 1,
                "Banner Theater": 1,
            },
        )

    def test_new_mixed_and_khmer_water_cases(self):
        self.assert_map(
            "Water 1 2 Sport 1 m 2 CBC Cola 1 m",
            {
                "Water": 2,
                "C-Sport": 1,
                "CBC": 1,
                "C-Cola": 1,
            },
        )

        self.assert_map(
            "New ទឹកសុទ្ធ 2",
            {
                "Water": 2,
            },
        )

        self.assert_map(
            "soft drink & beer= 0",
            {},
        )

        self.assert_map(
            "EXprezz=1,CBC 3333$=1",
            {
                "Exprez": 1,
                "CBC": 1,
            },
        )

        self.assert_map(
            "ED 08, Ize 0.8, Sport 0.8",
            {
                "C-ED": 1,
                "IZE": 1,
                "C-Sport": 1,
            },
        )

        self.assert_map(
            "Cambodai Spot+ 1",
            {
                "C-Sport": 1,
            },
        )

        self.assert_map(
            "wurlZ 1",
            {
                "Wurkz": 1,
            },
        )

    def test_september_verified_short_codes(self):
        cases = {
            "CCL:1=CCL:1=CCL:1=CCL:1": {
                "C-Cola": 4,
            },
            "CCL:1/CCL:1": {
                "C-Cola": 2,
            },
            "CCL:2": {
                "C-Cola": 2,
            },
            "New 2": {
                "CB Wedding": 1,
                "Wurkz Ice": 1,
            },
            "w1": {
                "Wurkz": 1,
            },
            "iez 1": {
                "IZE": 1,
            },
        }

        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assert_map(raw, expected)

    def test_verified_compact_size_and_typo_cases(self):
        cases = {
            "Dazz:08/Ize:0.8": {
                "Dazz": 1,
                "IZE": 1,
            },
            "Wurkz Ize and Cambodia Sports 3": {
                "Wurkz Ice": 1,
                "C-Sport": 3,
            },
        }

        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assert_map(raw, expected)

    def test_nbsp_outlet_name_is_not_lost(self):
        form = parse_form(
            "Dealer: RTK4\n"
            "Outlet\u00a0 Name:អុី ឡែន\n"
            "Phone :0713434207\n"
            "Outlet Type:RT\n"
            "Banner : New Wrukz ice 1"
        )

        self.assertIsNotNone(form)
        self.assertEqual(form.outlet_name, "អុី ឡែន")

    def test_short_outlet_and_type_labels_are_supported(self):
        cases = [
            (
                "PPR8",
                "អុី សុធា",
                "",
                "RT",
                "CBC Black=1",
            ),
            (
                "PPR8",
                "បង គា",
                "092942898",
                "Drink Shop",
                "CBL=1",
            ),
            (
                "PPR8",
                "ចែ ហួម",
                "0886150704",
                "RT",
                "CBB=1",
            ),
            (
                "MRS5",
                "ផ្ទះនំបញ្ចុក",
                "0967218167",
                "RT",
                "Wurkz 1, Ize1",
            ),
            (
                "MRS5",
                "ចែ ឆេង",
                "0976972966",
                "RT",
                "Ize 1",
            ),
            (
                "PPR8",
                "បង គឿយ",
                "",
                "RT",
                "CBL=1",
            ),
        ]

        for dealer, outlet, phone, outlet_type, banner in cases:
            raw = (
                f"Dealer: {dealer}\n"
                f"Outlet :{outlet}\n"
                f"Phone:{phone}\n"
                f"Type: {outlet_type}\n"
                f"Banner Type: {banner}\n"
                "*Product Display:Yes\n"
                "*Remark Issues:N/A"
            )

            with self.subTest(outlet=outlet):
                form = parse_form(raw)

                self.assertIsNotNone(form)
                self.assertEqual(form.outlet_name, outlet)
                self.assertTrue(form.outlet_type)


if __name__ == "__main__":
    unittest.main()
