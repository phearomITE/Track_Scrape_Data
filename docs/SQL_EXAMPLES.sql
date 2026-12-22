SELECT * FROM gold.vw_warehouse_status LIMIT 10;
SELECT * FROM gold.vw_banner_freshness;
SELECT * FROM gold.mv_daily_banner_performance ORDER BY report_date DESC,region,dealer_code;
SELECT * FROM gold.vw_banner_detail ORDER BY report_date DESC,region,dealer_code;
SELECT * FROM gold.vw_banner_form_summary ORDER BY report_date DESC,region,dealer;
SELECT * FROM gold.vw_banner_coverage ORDER BY report_date DESC,region,dealer;
SELECT * FROM gold.vw_powerbi_data_quality WHERE check_status='FAIL' ORDER BY checked_at DESC;
SELECT * FROM gold.vw_powerbi_reconciliation WHERE status='FAIL' ORDER BY checked_at DESC;
