-- All queries must return zero rows/count zero in a healthy warehouse.
select * from silver.banner_target where region='' or dealer_code='' or banner_target<0;
select * from silver.banner_detail where quantity<0;
select * from silver.banner_detail
 where lower(coalesce(original_token,'')) like '%wurkz special volleyball cup%';
select group_id,message_id,banner_key,count(*)
 from gold.fact_banner_installation group by 1,2,3 having count(*)>1;
