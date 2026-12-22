# Dashboard build

1. Get Data > PostgreSQL database.
2. Server: `localhost:5436`; database: `Data_Warehouse`.
3. Load the four governed `gold.vw_*` views listed in the semantic model.
4. Relate Target vs Actual to a calendar on `target_month`; filter by region and dealer.
5. Build cards for Actual, Target, Variance, Achievement %, and Duplicate Reports.
6. Add a dealer matrix and a duplicate-audit table. Refresh only after ETL status is `SUCCESS`.

Use `gold.vw_banner_wide` when the report requires the familiar Excel layout
with a separate quantity column for every official Banner type.

The reporting contract columns are `date`, `region`, `dealer_code`,
`outlet_name`, `outlet_type`, `phone`, `sender_name`, `banner`, `banner_name`,
`banner_quantity`, `latitude`, `longitude`, and `open_map`. `sender_name`
corrects the requested `ender_name` typo.

October 2026: approved targets total 2,185 across 65 dealers. Rebuild/run the ETL and refresh Target vs Actual; see `VERIFY_OCTOBER_TARGETS.sql`.
