# Run the Banner-only local warehouse

## First time

1. Start Docker Desktop.
2. Open `.env` and change `POSTGRES_PASSWORD=change_me` if desired. If the
   Docker volume already exists, continue using its original password.
3. Double-click `run_postgresql_docker.bat`.
4. Double-click `run_telegram_test.bat` and complete Telegram login once.
5. Double-click `run_full_warehouse.bat` once.
6. Double-click `warehouse_status.bat` and confirm SUCCESS.
7. Double-click `install_daily_schedule.bat` to automate the Banner pipeline.
8. Connect pgAdmin/Power BI to `127.0.0.1:5436`, database `Data_Warehouse`,
   user `postgres`, using the `.env` password.

## Every next day

The scheduled task runs `run_daily_banner_automation.bat`: Banner Telegram
scrape, SQLite update, PostgreSQL incremental load, validation, then status.
Refresh Power BI only when the latest load is SUCCESS.

## Data flow

```mermaid
flowchart TD
  T[Telegram] --> S[Python scraper]
  S --> O[SQLite operational data]
  O --> E[Incremental Python ETL]
  E --> B[Bronze raw JSON]
  B --> C[Silver clean tables]
  C --> G[Gold facts and dimensions]
  G --> P[Power BI, CSV, SQL]
  E --> Q[Quality and reconciliation]
```

## Use warehouse data

```powershell
# See health and counts
.\.venv\Scripts\python.exe -m warehouse.operations status

# See all warehouse objects
.\.venv\Scripts\python.exe -m warehouse.operations list

# Export selected datasets to CSV
.\.venv\Scripts\python.exe -m warehouse.operations export daily_banner
.\.venv\Scripts\python.exe -m warehouse.operations export banner_detail
.\.venv\Scripts\python.exe -m warehouse.operations export banner_forms
```

Or double-click `export_powerbi_csv.bat` to export every approved reporting
dataset. Use pgAdmin or Power BI for interactive analysis.

## Automate every day

Run `install_daily_schedule.bat` once as a Windows user allowed to create
scheduled tasks. It registers the incremental warehouse pipeline for 18:15
Cambodia time. Keep the PC and Docker Desktop running at that time.

## Backup

Double-click `backup_warehouse.bat`. It saves both a PostgreSQL backup and a
timestamped copy of the operational SQLite database under `backups/`.
# Fresh install without `data/banner_tracking.db`

The bundled January-July archive and August workbook can now be loaded even
when the live Telegram SQLite database has not been copied yet. Run:

```powershell
docker compose build --no-cache warehouse-etl warehouse-status
.\run_local_warehouse.bat full
.\run_local_warehouse.bat export-wide
.\run_local_warehouse.bat status
```

The full-load output will show `HISTORY_ONLY_NO_SQLITE` until the scraper
creates `data\banner_tracking.db`. After that, incremental loads automatically
use the live database and show `LIVE_SQLITE`.
