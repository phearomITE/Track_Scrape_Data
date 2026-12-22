import unittest
from pathlib import Path


class WarehouseContractTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = Path(__file__).resolve().parents[1]
        cls.core = (root / "warehouse/sql/00_banner_core.sql").read_text(encoding="utf-8").lower()
        cls.mart = (root / "warehouse/sql/02_banner_only.sql").read_text(encoding="utf-8").lower()

    def test_append_only_history_and_target_fact_exist(self):
        self.assertIn("bronze.source_record_history", self.core)
        self.assertIn("gold.fact_banner_target", self.core)

    def test_clean_january_through_august_sources_are_authoritative(self):
        self.assertIn("clean_jan_jul_banner_forms", self.core)
        self.assertIn("clean_jan_jul_banner_details", self.core)
        self.assertIn("clean_august_banner_forms", self.core)
        self.assertIn("clean_august_banner_details", self.core)
        self.assertIn("date '2026-01-01'", self.core)
        self.assertIn("date '2026-08-31'", self.core)

    def test_gold_uses_shared_canonical_flags(self):
        canonical = self.mart.split("with canonical as", 1)[1].split("insert into gold.fact_banner_installation", 1)[0]
        self.assertIn("f.is_canonical_banner", canonical)
        self.assertIn("f.is_reportable_banner", canonical)
        self.assertIn("d.status in ('ok','special')", canonical)
        self.assertNotIn("not exists", canonical)
        self.assertIn("is_canonical_banner", self.core)
        root = Path(__file__).resolve().parents[1]
        selector = (root / "warehouse/etl/banner_identity.py").read_text()
        self.assertIn("from banner_tracker.banner_identity import select_banner_reports", selector)
        run = (root / "warehouse/etl/run.py").read_text()
        self.assertLess(run.index("refresh_banner_identity(connection)"),
                        run.index('SELECT gold.refresh_banner_dimensions_and_facts'))

    def test_duplicate_audit_uses_same_canonical_decision(self):
        audit = self.mart.split("create or replace view gold.vw_duplicate_banner_reports", 1)[1].split(
            "create or replace view gold.vw_banner_target_vs_actual", 1)[0]
        self.assertIn("f.canonical_message_id kept_message_id", audit)
        self.assertIn("not f.is_canonical_banner", audit)

    def test_powerbi_contract_views_exist(self):
        self.assertIn("gold.vw_banner_reporting", self.mart)
        self.assertIn("gold.vw_banner_target_vs_actual", self.mart)
        self.assertIn("gold.vw_duplicate_banner_reports", self.mart)
        self.assertIn("gold.vw_banner_wide", self.mart)
        self.assertIn("drop view if exists gold.vw_banner_wide", self.mart)
        self.assertIn('as "date"', self.mart)
        self.assertIn('form.latitude as "latitude"', self.mart)
        self.assertIn('form.longitude as "longitude"', self.mart)
        self.assertIn('as "banner quantity"', self.mart)
        self.assertNotIn('as "total banner"', self.mart)
        wide = self.mart.split("create or replace view gold.vw_banner_wide as", 1)[1]
        self.assertIn("sum(f.banner_quantity) filter(where b.banner_name in", wide)
        self.assertIn("having coalesce(sum(f.banner_quantity) filter", wide)

    def test_powerbi_total_has_warehouse_quality_check(self):
        run_source = (Path(__file__).resolve().parents[1] / "warehouse/etl/run.py").read_text(
            encoding="utf-8"
        ).lower()
        self.assertIn("powerbi_wide_total_matches_official_brands", run_source)
        self.assertIn('"banner quantity" <> "cbc"+"cb 4.4"', run_source)
        self.assertIn('as "# outlets"', self.mart)
        self.assertIn('as "message id"', self.mart)

    def test_gold_excludes_non_reportable_banner_types(self):
        run_source = (Path(__file__).resolve().parents[1] / "warehouse/etl/run.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("is_reportable_banner", self.core)
        self.assertIn("and f.is_reportable_banner", self.mart)
        self.assertIn("non_reportable_banner_excluded_from_gold", run_source)

    def test_wide_view_contains_requested_columns(self):
        for column in (
            "region", "dealer", "outlet name", "outlet type", "phone", "banner",
            "latitude", "longitude", "open map", "sender", "raw", "day", "month",
            "cbc", "cb 4.4", "cb black", "cb lite", "c-cola", "c-ed", "c-sport",
            "cb wedding", "dazz", "dazz zero", "exprez", "wurkz ice", "wurkz",
            "water", "ize",
        ):
            self.assertIn(f'"{column}"', self.mart)

    def test_driver_sql_has_no_percent_wildcard_placeholders(self):
        # Migrations are executed with psycopg exec_driver_sql; a raw LIKE
        # '%word%' is parsed as an invalid DBAPI %w placeholder.
        self.assertNotRegex(self.core, r"like\s+'%[a-z]")

    def test_reporting_child_is_dropped_before_detail_parent(self):
        child = self.mart.index("drop view if exists gold.vw_banner_reporting")
        parent = self.mart.index("drop view if exists gold.vw_banner_detail")
        self.assertLess(child, parent)


if __name__ == "__main__":
    unittest.main()
