from pathlib import Path

from banner_tracker.parser import BannerNormalizer, is_non_banner_text


def normalizer():
    return BannerNormalizer(Path(__file__).resolve().parents[1] / "config" / "banner_aliases.json")


def test_wurkz_special_volleyball_cup_is_not_a_banner():
    parser = normalizer()
    assert parser.parse("Wurkz Special Volleyball cup") == []
    assert parser.parse("Wurkz Special volleyball cup 1") == []
    assert is_non_banner_text(" WURKZ\u00a0Special  Volleyball Cup ")
    assert is_non_banner_text("Wurkz Special Volleyball Cup: 1")


def test_normal_wurkz_still_counts():
    items = normalizer().parse("Wurkz 1")
    assert [(x.official_name, x.quantity) for x in items] == [("Wurkz", 1)]
