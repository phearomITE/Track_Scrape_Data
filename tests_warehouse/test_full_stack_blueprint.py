from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

def read(path): return (ROOT/path).read_text(encoding="utf-8")

def test_compose_contains_local_warehouse_services_only():
    compose=read("docker-compose.yml")
    for service in ("postgres:","warehouse-etl:","warehouse-status:"):
        assert service in compose
    assert "api:" not in compose and "frontend:" not in compose

def test_sqlite_is_mounted_read_only():
    compose=read("docker-compose.yml")
    assert "./data:/source:ro" in compose

def test_security_revokes_public_and_documents_grain():
    sql=read("warehouse/sql/03_security_observability.sql")
    assert "REVOKE ALL" in sql
    assert "warehouse_reader" in sql
    assert "Grain:" in sql

def test_dbt_and_ci_exist():
    assert (ROOT/"dbt/dbt_project.yml").exists()
    assert (ROOT/".github/workflows/ci.yml").exists()
