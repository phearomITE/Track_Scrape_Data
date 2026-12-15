# Banner Data Warehouse production runbook

## System boundary

This warehouse is dedicated to Banner data. Telegram collection and the
historical Excel mapping feed the operational SQLite store. The ETL integrates
that data into PostgreSQL and publishes governed Gold objects for Power BI.

```mermaid
flowchart TD
  A[Telegram Banner groups] --> B[Parser and validation]
  H[Historical Banner mapping] --> C[SQLite operational store]
  B --> C
  C --> D[Incremental ETL]
  D --> E[Bronze lineage]
  E --> F[Silver clean data]
  F --> G[Gold star schema and Power BI]
  D --> Q[Quality reconciliation audit]
```

## Data contracts

| Layer | Purpose | Main objects |
|---|---|---|
| Source | Operational collection and checkpoints | SQLite `banner_forms`, `banner_details`, `scrape_coverage` |
| Bronze | Immutable-style payload lineage and hashes | `bronze.banner_source_record` |
| Silver | Typed, cleaned and integrated Banner records | `silver.banner_form`, `silver.banner_detail` |
| Gold | Historical star schema and analytical interface | dimensions, `fact_banner_installation`, reporting views |
| Control | Batches, watermarks, quality and reconciliation | `control.etl_batch`, `etl_watermark`, quality results |

The fact grain is one Telegram form, identified by Group ID and Message ID,
times one normalized Banner brand. Re-runs use keys and hashes, so full and
incremental loads are idempotent.

## Installation and first load

```powershell
.\run_postgresql_docker.bat
.\run_telegram_test.bat
.\run_full_warehouse.bat
.\warehouse_status.bat
```

The operational entrypoints create `.venv` automatically when it is missing.
Never distribute `.env`, the Telegram session, or the operational SQLite file.

## Daily production flow

```powershell
.\run_daily_banner_automation.bat
```

This performs Banner-only scraping, SQLite upserts, incremental Bronze/Silver/
Gold processing, data-quality checks, reconciliation, and a final status check.
Use `install_daily_schedule.bat` once to register the Windows scheduled task.

## Power BI interface

Connect to `127.0.0.1:5436`, database `Data_Warehouse`, and use Gold reporting
objects. `gold.vw_powerbi_banner` is the primary detail source;
`gold.mv_daily_banner_performance` is the optimized daily aggregate.

## Operations

```powershell
.\warehouse_status.bat
.\backup_warehouse.bat
docker logs --tail 200 data-warehouse-postgres
```

A production run is accepted only when the ETL batch is `SUCCESS`, every data
quality check is `PASS`, and reconciliation difference is zero. Investigate a
failed run before refreshing Power BI. Back up PostgreSQL and SQLite before any
schema or parser migration affecting historical records.

## Parser-rule deployment

After installing a release containing new verified Banner parsing cases, run
the following once. It reparses saved SQLite history and then performs a full
PostgreSQL synchronization without scraping Telegram again:

```powershell
.\rebuild_banner_history_and_warehouse.bat
```

Normal daily runs automatically reparse their configured lookback window before
the incremental warehouse load, so newly arrived and edited reports use the
current parser rules.
