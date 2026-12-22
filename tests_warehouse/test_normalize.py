from warehouse.etl.normalize import clean_text, normalize_code, normalize_outlet_type, valid_coordinate

def test_normalization():
    assert clean_text("  A   B ") == "A B"
    assert normalize_code(" ca 1 ") == "CA1"
    assert normalize_outlet_type("R/T") == "RT"
    assert normalize_outlet_type("d/s") == "DS"
    assert valid_coordinate(11.55,104.9)
    assert not valid_coordinate(111,104.9)

