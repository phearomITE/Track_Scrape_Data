from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def read(relative_path: str) -> str:
    return (ROOT / relative_path).read_text(encoding="utf-8")


def test_docker_helper_reuses_fixed_container_name():
    script = read("scripts/docker_postgres.ps1")
    assert '"data-warehouse-postgres"' in script
    assert 'docker ps -a --filter "name=^/$containerName$"' in script
    assert "docker start $containerName" in script


def test_setup_and_etl_use_shared_docker_helper():
    for filename in ("scripts/setup_windows.ps1", "scripts/run_warehouse.ps1"):
        script = read(filename)
        assert 'docker_postgres.ps1' in script
        assert "Start-WarehousePostgres" in script
        assert "docker compose --profile tools run" not in script


def test_backup_does_not_depend_on_compose_ownership():
    script = read("scripts/backup_warehouse.ps1")
    assert "docker exec data-warehouse-postgres pg_dump" in script
    assert "docker compose exec" not in script
