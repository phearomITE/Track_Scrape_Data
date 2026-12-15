# Banner warehouse data dictionary

| Object | Meaning | Grain |
|---|---|---|
| `bronze.source_record` | Raw Banner source payload, hash and lineage | source + key |
| `silver.telegram_group` | Execution/Banner Mapping dealer group | Telegram group |
| `silver.banner_form` | Clean Banner report header and outlet | group + message |
| `silver.banner_detail` | Normalized Banner and quantity | form + Banner + status |
| `silver.scrape_coverage` | Completed Banner scrape date | group + date |
| `gold.dim_date` | Calendar attributes | date |
| `gold.dim_dealer` | Dealer and region | dealer |
| `gold.dim_employee` | Telegram submitter | Telegram ID |
| `gold.dim_outlet` | Integrated outlet identity and GPS | dealer + phone + name |
| `gold.dim_banner` | Normalized Banner name | Banner |
| `gold.fact_banner_installation` | Banner installation quantity | form + Banner |
| `control.etl_batch` | Full/incremental load history | batch UUID |
| `control.etl_watermark` | Last source timestamp | source table |
| `control.data_quality_result` | Banner quality results | batch + check |
| `control.reconciliation_result` | Source-target count proof | batch + object |
# Geographic enrichment

`gold.vw_banner_wide` exposes `Province`, `District`, and `Commune` immediately
after `Latitude` and `Longitude`. During each warehouse refresh, distinct new
coordinate pairs are resolved offline against
`reference/CambodiaCommuneBoundaries.geojson` and cached in
`silver.coordinate_geography`. Coordinates outside the Cambodia boundary keep
explicit non-blank labels (`Outside Cambodia`, `Unknown District`, and
`Unknown Commune`) so they are visible for data-quality review rather than
appearing as blanks in Power BI.

