{{ config(materialized='view') }}

select * from {{ source('gold', 'vw_banner_target_vs_actual') }}
