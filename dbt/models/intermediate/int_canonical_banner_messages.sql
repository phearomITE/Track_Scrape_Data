{{ config(materialized='view') }}

-- The PostgreSQL Gold refresh owns canonical selection. This model exposes
-- that governed result to downstream dbt marts without reimplementing dedup.
select * from {{ source('gold', 'vw_banner_reporting') }}
