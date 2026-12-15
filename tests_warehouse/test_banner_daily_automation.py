from pathlib import Path

ROOT=Path(__file__).parents[1]

def test_daily_pipeline_scrapes_before_warehouse_load():
    source=(ROOT/"scripts"/"daily_pipeline.ps1").read_text(encoding="utf-8")
    assert source.index("scrape_banner_daily") < source.index("run_warehouse.ps1")
    assert "Warehouse ETL was not started" in source

def test_task_scheduler_does_not_skip_telegram():
    source=(ROOT/"scripts"/"install_daily_task.ps1").read_text(encoding="utf-8")
    assert "-SkipTelegramScrape" not in source

def test_main_exposes_banner_daily_command():
    source=(ROOT/"main.py").read_text(encoding="utf-8")
    assert '"scrape_banner_daily"' in source
    assert 'track="BANNER"' in source

def test_sql_directory_is_banner_only():
    sql="\n".join(p.read_text(encoding="utf-8") for p in (ROOT/"warehouse"/"sql").glob("*.sql"))
    assert "fact_banner_installation" in sql
    assert "mv_daily_banner_performance" in sql
    assert "fact_outlet_visit" not in sql

def test_banner_reporting_views_are_rebuilt_for_safe_upgrade():
    sql=(ROOT/"warehouse"/"sql"/"02_banner_only.sql").read_text(encoding="utf-8")
    assert sql.index("DROP VIEW IF EXISTS gold.vw_banner_detail") < sql.index("CREATE OR REPLACE VIEW gold.vw_banner_detail")
    assert sql.index("DROP MATERIALIZED VIEW IF EXISTS gold.mv_daily_banner_performance") < sql.index("CREATE MATERIALIZED VIEW IF NOT EXISTS gold.mv_daily_banner_performance")
