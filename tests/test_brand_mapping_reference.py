import unittest
from pathlib import Path

from banner_tracker.parser import BannerNormalizer


ROOT = Path(__file__).resolve().parents[1]


class BrandMappingReferenceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")

    def quantities(self, text):
        return {
            item.official_name: item.quantity
            for item in self.normalizer.parse(text)
            if item.status == "OK"
        }

    def test_reference_spellings_and_abbreviations(self):
        cases = {
            ". CBL 1": {"CB Lite": 1},
            "... Expreze 1": {"Exprez": 1},
            ".CBC 4.4 =1": {"CB 4.4": 1},
            ".CBC black 1": {"CB Black": 1},
            "1 camboda water": {"Water": 1},
            "CB Original 1": {"CBC": 1},
            "CB. Premium 2": {"CBC": 2},
            "Cambodia Energy:1": {"C-ED": 1},
            "CBC sport :1": {"C-Sport": 1},
            "Weeding 1": {"CB Wedding": 1},
            "WI 0.8": {"Wurkz Ice": 1},
            "VURKZ 1": {"Wurkz": 1},
            "Ize 250ml": {"IZE": 1},
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(self.quantities(raw), expected)

    def test_multiple_brands_in_one_segment(self):
        cases = {
            "C.Cola1.Exprezz1": {"C-Cola": 1, "Exprez": 1},
            "Dazz & Exprez": {"Dazz": 1, "Exprez": 1},
            "Beer Cambodia1 IZE": {"CB Wedding": 1, "C-Sport": 1, "IZE": 1},
            "New DAZZ 1.Wurkz ice 1": {"Dazz": 1, "Wurkz Ice": 1},
            "CB-cola1 , CB-Black1 , Ize1 , CB-EnergyDrink1": {"C-Cola": 1, "CB Black": 1, "IZE": 1, "C-ED": 1},
            "Dazz 1 / CBB 1 / Exprez 1": {"Dazz": 1, "CB Black": 1, "Exprez": 1},
            "CBC 4.4 2/CB Black 2": {"CB 4.4": 2, "CB Black": 2},
            "4.4:1, CBL1": {"CB 4.4": 1, "CB Lite": 1},
            "CB Cola 0,8m, CB Black 0,8m": {"C-Cola": 1, "CB Black": 1},
            "CW 1 / CBC 1": {"Water": 1, "CBC": 1},
            "CBL/CBED": {"CB Lite": 1, "C-ED": 1},
            "Soft Drink 2": {"C-ED": 1, "Dazz Zero": 1},
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(self.quantities(raw), expected)

    def test_dimensions_and_descriptors_count_as_one(self):
        cases = {
            "CB : 0.8": {"CBC": 1},
            "C-Cola 0.8": {"C-Cola": 1},
            "Exprez 0.8": {"Exprez": 1},
            "Wurkz 0.8": {"Wurkz": 1},
            "Ize 1.8m": {"IZE": 1},
            "DAZZ 8h 1": {"Dazz": 1},
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(self.quantities(raw), expected)

    def test_unknown_text_is_not_forced_to_official_brand(self):
        parsed = self.normalizer.parse("RT")
        self.assertEqual(len(parsed), 1)
        self.assertTrue(parsed[0].status.startswith("NEED_REVIEW"))

    def test_numbered_business_mapping_examples(self):
        cases = {
            "WZ 1, CBL 1": {"Wurkz": 1, "CB Lite": 1},
            "Wurkz1": {"Wurkz": 1},
            "WURKZ ICE1": {"Wurkz Ice": 1},
            "Wurkz Ice 1 / Sport 1": {"Wurkz Ice": 1, "C-Sport": 1},
            "Wurkz ICE 1 / CBB 1": {"Wurkz Ice": 1, "CB Black": 1},
            "Wurkz Ice 0.8, C-Cola 0.8": {"Wurkz Ice": 1, "C-Cola": 1},
            "Wurkz 1, Wurkz Ice 1": {"Wurkz": 1, "Wurkz Ice": 1},
            "Wurkz 1, Ize 1": {"Wurkz": 1, "IZE": 1},
            "Wurkz 1, Dazz 1": {"Wurkz": 1, "Dazz": 1},
            "Wurkz 1, CB Sport 1": {"Wurkz": 1, "C-Sport": 1},
            "water 1,CB Sport 1": {"Water": 1, "C-Sport": 1},
            "lZE 1": {"IZE": 1},
            "I": {"IZE": 1},
            "Ize=1: CBB": {"IZE": 1, "CB Black": 1},
            "ize 1.8m. / CBC 4.4 1.8m": {"IZE": 1, "CB 4.4": 1},
            "Ize 1, ED 1": {"IZE": 1, "C-ED": 1},
            "IZE 1 / Dazz 1": {"IZE": 1, "Dazz": 1},
            "Exprezz 2, Wurkz Ice1": {"Exprez": 2, "Wurkz Ice": 1},
            "Exprezz 1, Wurkz 1": {"Exprez": 1, "Wurkz": 1},
            "Cambodia Energy 1": {"C-ED": 1},
            "Dazz & Exprez": {"Dazz": 1, "Exprez": 1},
            "CW 1 / CBC 1": {"Water": 1, "CBC": 1},
            "C-Spirt+ 1": {"C-Sport": 1},
            "Cola1,water1": {"C-Cola": 1, "Water": 1},
            "Cambodia Cola1": {"C-Cola": 1},
            "4.4:1, CBL1": {"CB 4.4": 1, "CB Lite": 1},
            "1(CB 4.4, 1m x 3m)": {"CB 4.4": 1},
            "CB Like 1": {"CB Lite": 1},
            "c.black Giant1": {"CB Black": 1},
            "Cambodia Sport : 1 and IZE : 1": {"C-Sport": 1, "IZE": 1},
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(self.quantities(raw), expected)

    def test_size_continuation_does_not_create_review_item(self):
        items = self.normalizer.parse("1(CB 4.4, 1m x 3m)")
        self.assertEqual(
            [(item.official_name, item.quantity, item.status) for item in items],
            [("CB 4.4", 1, "OK")],
        )

    def test_package_size_330_is_not_banner_quantity(self):
        items = self.normalizer.parse("CB Cola 330 1")
        self.assertEqual(
            [(item.official_name, item.quantity, item.status) for item in items],
            [("C-Cola", 1, "OK")],
        )

    def test_ex300_size_and_ed_quantity(self):
        self.assertEqual(
            self.quantities("Ex300 1 ED 1"),
            {"Exprez": 1, "C-ED": 1},
        )

    def test_new_business_aliases_and_layout_examples(self):
        cases = {
            "c-sport2/Exprezz 2/wurkz 2": {"C-Sport": 2, "Exprez": 2, "Wurkz": 2},
            "BLACK 1": {"CB Black": 1},
            "C Spot 1": {"C-Sport": 1},
            "Work Ice1": {"Wurkz Ice": 1},
            "New Wrukz 1": {"Wurkz": 1},
            "CB4.4, 1": {"CB 4.4": 1},
            "CBC 4.4, 1": {"CB 4.4": 1},
            "lCE 1": {"Wurkz Ice": 1},
            "WK Ice=1": {"Wurkz Ice": 1},
            "w.ice 1": {"Wurkz Ice": 1},
            "C.sporr 1": {"C-Sport": 1},
            "C.spory+1": {"C-Sport": 1},
            "WC 1": {"Water": 1},
            "Cambodia Lite 1": {"CB Lite": 1},
            "1 CB water": {"Water": 1},
            "C cala1": {"C-Cola": 1},
            "2(Lite, Wurkz: 0.8m x 2m)": {"CB Lite": 1, "Wurkz": 1},
            "2x4m/CBC and Water2": {"CBC": 1, "Water": 2},
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(self.quantities(raw), expected)

        for raw in ["CB4.4, 1", "CBC 4.4, 1"]:
            with self.subTest(status_raw=raw):
                self.assertTrue(all(item.status == "OK" for item in self.normalizer.parse(raw)))


if __name__ == "__main__":
    unittest.main()
