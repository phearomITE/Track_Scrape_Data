from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def read(relative_path: str) -> str:
    return (ROOT / relative_path).read_text(encoding="utf-8")


def test_safe_environment_template_exists():
    example = read(".env.example")
    assert "POSTGRES_PASSWORD=change_me" in example
    assert "TELEGRAM_API_HASH=replace_me" in example
    assert "BANNER_DAILY_LOOKBACK_DAYS=1" in example


def test_entrypoints_bootstrap_missing_virtual_environment():
    for relative_path in (
        "scripts/setup_windows.ps1",
        "scripts/run_warehouse.ps1",
        "scripts/daily_pipeline.ps1",
    ):
        script = read(relative_path)
        assert "python_environment.ps1" in script
        assert "Initialize-PythonEnvironment" in script


def test_parser_regression_cases_are_documented():
    cases = read("reference/Pasted markdown.md")
    assert "Dazz:08/Ize:0.8" in cases
    assert "Wurkz Ize and Cambodia Sports 3" in cases


def test_daily_pipeline_reparses_lookback_and_history_migration_exists():
    main = read("main.py")
    assert '"banner_daily_rebuild"' in main
    assert "db.rebuild_banner_details(" in main
    migration = read("scripts/rebuild_banner_history.ps1")
    assert "main.py rebuild_banner_data" in migration
    assert 'run_warehouse.ps1" -Full' in migration
