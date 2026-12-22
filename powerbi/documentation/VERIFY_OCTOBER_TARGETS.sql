-- Expected: 65 dealers and 2185 target banners, one row per dealer.
SELECT target_month, count(*) AS dealers, sum(banner_target) AS banner_target
FROM gold.vw_banner_target_vs_actual
WHERE target_month = DATE '2026-10-01'
GROUP BY target_month;

-- Expected canonical region totals: 460,360,285,265,270,175,250,120.
SELECT region, count(*) AS dealers, sum(banner_target) AS banner_target,
       sum(actual_banner_quantity) AS actual_banner_quantity
FROM gold.vw_banner_target_vs_actual
WHERE target_month = DATE '2026-10-01'
GROUP BY region ORDER BY region;
