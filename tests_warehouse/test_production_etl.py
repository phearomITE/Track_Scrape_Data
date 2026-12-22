import sqlite3
from warehouse.etl.run import SOURCE_SPECS, source_key

def test_source_keys_are_stable_and_specific():
    assert source_key("banner_forms", {"group_id":1,"message_id":2}) == "1|2"
    assert source_key("banner_details", {"group_id":1,"message_id":2,"banner_name":"WATER","status":"OK"}) == "1|2|WATER|OK"
    assert source_key("scrape_coverage", {"track":"BANNER","group_id":1,"report_date":"2026-09-07"}) == "BANNER|1|2026-09-07"

def test_required_source_specifications_present():
    assert set(SOURCE_SPECS) == {
        "telegram_groups", "banner_forms", "banner_details", "scrape_coverage"
    }

def test_banner_only_scope_excludes_other_business_domains():
    assert "outlet_visits" not in SOURCE_SPECS
    assert "invalid_reports" not in SOURCE_SPECS
    assert "locations" not in SOURCE_SPECS
