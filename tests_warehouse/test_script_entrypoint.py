from pathlib import Path

def test_connection_script_adds_project_root_before_warehouse_import():
    source=(Path(__file__).parents[1]/"scripts"/"test_postgres_connection.py").read_text(encoding="utf-8")
    assert "sys.path.insert(0, str(PROJECT_ROOT))" in source
    assert source.index("sys.path.insert") < source.index("from warehouse.etl.config")

def test_windows_scripts_check_native_exit_codes():
    root=Path(__file__).parents[1]/"scripts"
    for name in ("setup_windows.ps1","run_warehouse.ps1"):
        assert "Confirm-NativeSuccess" in (root/name).read_text(encoding="utf-8")
