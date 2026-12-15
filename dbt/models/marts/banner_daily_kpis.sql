select report_date,region,dealer_code,
       count(distinct (group_id,message_id)) banner_forms,
       count(distinct outlet_name) unique_outlets,
       sum(banner_quantity) banner_quantity,
       round(100.0*avg(gps_available::int),2) gps_completion_pct
from {{ source('gold','vw_banner_detail') }}
group by 1,2,3
