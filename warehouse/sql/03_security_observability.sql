-- Idempotent least-privilege roles. Passwords must be set by the deployment
-- secret manager, never in this migration.
DO $$ BEGIN
 IF NOT EXISTS (SELECT 1 FROM pg_roles WHERE rolname='warehouse_etl') THEN CREATE ROLE warehouse_etl NOLOGIN; END IF;
 IF NOT EXISTS (SELECT 1 FROM pg_roles WHERE rolname='warehouse_reader') THEN CREATE ROLE warehouse_reader NOLOGIN; END IF;
END $$;

REVOKE ALL ON SCHEMA bronze,silver,control,gold,quarantine FROM PUBLIC;
REVOKE ALL ON ALL TABLES IN SCHEMA bronze,silver,control,gold,quarantine FROM PUBLIC;
GRANT USAGE ON SCHEMA bronze,silver,control,gold,quarantine TO warehouse_etl;
GRANT SELECT,INSERT,UPDATE,DELETE ON ALL TABLES IN SCHEMA bronze,silver,control,gold,quarantine TO warehouse_etl;
GRANT USAGE,SELECT ON ALL SEQUENCES IN SCHEMA bronze,silver,control,gold,quarantine TO warehouse_etl;
GRANT EXECUTE ON ALL FUNCTIONS IN SCHEMA silver,gold TO warehouse_etl;
GRANT USAGE ON SCHEMA gold TO warehouse_reader;
GRANT SELECT ON ALL TABLES IN SCHEMA gold TO warehouse_reader;
ALTER DEFAULT PRIVILEGES IN SCHEMA gold GRANT SELECT ON TABLES TO warehouse_reader;

CREATE OR REPLACE VIEW gold.vw_pipeline_sla AS
SELECT batch_id,pipeline_name,load_type,status,started_at,finished_at,
 extract(epoch FROM coalesce(finished_at,now())-started_at)::integer duration_seconds,
 CASE WHEN status='RUNNING' AND started_at < now()-interval '60 minutes' THEN true ELSE false END AS is_stuck,
 error_message FROM control.etl_batch;

CREATE OR REPLACE VIEW gold.vw_data_quality_score AS
SELECT batch_id,checked_at::date check_date,count(*) checks,
 count(*) FILTER (WHERE status='PASS') passed,
 round(100.0*count(*) FILTER (WHERE status='PASS')/nullif(count(*),0),2) quality_score_pct,
 sum(failed_rows) failed_rows
FROM control.data_quality_result GROUP BY batch_id,checked_at::date;

COMMENT ON TABLE gold.fact_banner_installation IS 'Grain: one Telegram banner form (group_id,message_id) per normalized banner.';
COMMENT ON TABLE gold.fact_banner_target IS 'Grain: one dealer per target month.';
COMMENT ON VIEW gold.vw_banner_detail IS 'Governed row-level Banner dataset for API and Power BI.';
GRANT SELECT ON gold.vw_pipeline_sla,gold.vw_data_quality_score TO warehouse_reader;
