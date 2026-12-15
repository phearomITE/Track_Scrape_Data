# PostgreSQL with Docker — local guide

## First installation

1. Start Docker Desktop and wait until its engine is running.
2. Open `.env.example`, choose a password, but do not rename it manually.
3. Double-click `run_postgresql_docker.bat`.
4. The setup creates `.env`, Python `.venv`, PostgreSQL, four warehouse schemas,
   and tests the connection.
5. Double-click `run_full_warehouse.bat` for the initial SQLite-to-PostgreSQL load.

## pgAdmin connection

| Setting | Value |
|---|---|
| Name | Data Warehouse |
| Host | `127.0.0.1` |
| Port | `5436` |
| Maintenance database | `Data_Warehouse` |
| Username | `postgres` |
| Password | `POSTGRES_PASSWORD` from `.env` |

After saving, expand Databases → Data_Warehouse → Schemas. You should see
`bronze`, `silver`, `gold`, and `control`.

## Daily run

Double-click `run_daily_banner_automation.bat`. It scrapes only Banner data,
updates SQLite, reuses or starts the local PostgreSQL container, loads only new
or changed records, performs quality checks, and prints warehouse status.

The scripts also support a PostgreSQL container created by an older copy of
this project. If `data-warehouse-postgres` already exists, it is reused rather
than recreated, so Docker does not report a container-name conflict.

## Useful commands

```powershell
docker ps --filter "name=data-warehouse-postgres"
docker logs -f data-warehouse-postgres
docker restart data-warehouse-postgres
docker stop data-warehouse-postgres
.\.venv\Scripts\python.exe scripts\test_postgres_connection.py
```

## Common errors

- Connection refused: Docker Desktop or the PostgreSQL container is stopped.
- Password authentication failed: pgAdmin password differs from `.env`.
- Port already allocated: another program uses port 5436; stop it or change
  `POSTGRES_PORT` in `.env` and use the same port in pgAdmin and Power BI.
- Schemas missing: run `\.venv\Scripts\python.exe scripts\apply_warehouse_migrations.py`.
- Changed password does not work: PostgreSQL passwords are applied only when a
  new data volume is created. Either restore the old password or explicitly
  change it with SQL. Do not delete the volume if it contains needed data.
