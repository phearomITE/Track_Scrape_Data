CREATE SCHEMA IF NOT EXISTS control;
CREATE SCHEMA IF NOT EXISTS bronze;
CREATE SCHEMA IF NOT EXISTS silver;
CREATE SCHEMA IF NOT EXISTS gold;
CREATE SCHEMA IF NOT EXISTS quarantine;

CREATE TABLE IF NOT EXISTS control.etl_batch(
 batch_id uuid PRIMARY KEY,pipeline_name text NOT NULL,load_type text NOT NULL,
 status text NOT NULL,started_at timestamptz NOT NULL,finished_at timestamptz,
 source_counts jsonb,error_message text,
 CHECK(status IN ('RUNNING','SUCCESS','FAILED','QUALITY_FAILED')));
CREATE TABLE IF NOT EXISTS control.etl_watermark(
 source_name text PRIMARY KEY,watermark_value text NOT NULL,
 updated_at timestamptz NOT NULL,batch_id uuid);
ALTER TABLE control.etl_batch ADD COLUMN IF NOT EXISTS load_type text NOT NULL DEFAULT 'INCREMENTAL';
ALTER TABLE control.etl_watermark ADD COLUMN IF NOT EXISTS batch_id uuid;
CREATE TABLE IF NOT EXISTS control.data_quality_result(
 result_id bigserial PRIMARY KEY,batch_id uuid REFERENCES control.etl_batch,
 check_name text NOT NULL,status text NOT NULL,failed_rows bigint NOT NULL,
 checked_at timestamptz DEFAULT now());
CREATE TABLE IF NOT EXISTS control.reconciliation_result(
 reconciliation_id bigserial PRIMARY KEY,batch_id uuid REFERENCES control.etl_batch,
 source_object text NOT NULL,target_object text NOT NULL,source_count bigint NOT NULL,
 target_count bigint NOT NULL,difference bigint NOT NULL,status text NOT NULL,
 checked_at timestamptz DEFAULT now());

CREATE TABLE IF NOT EXISTS bronze.source_record(
 source_table text NOT NULL,source_key text NOT NULL,source_timestamp text,
 payload jsonb NOT NULL,row_hash char(64) NOT NULL,batch_id uuid NOT NULL,
 ingested_at timestamptz NOT NULL DEFAULT now(),PRIMARY KEY(source_table,source_key));
CREATE INDEX IF NOT EXISTS ix_bronze_source_time ON bronze.source_record(source_table,source_timestamp);
CREATE INDEX IF NOT EXISTS ix_bronze_payload ON bronze.source_record USING gin(payload);
CREATE TABLE IF NOT EXISTS bronze.source_record_history(
 history_id bigserial PRIMARY KEY,source_table text NOT NULL,source_key text NOT NULL,
 source_timestamp text,payload jsonb NOT NULL,row_hash char(64) NOT NULL,batch_id uuid NOT NULL,
 ingested_at timestamptz NOT NULL DEFAULT now(),UNIQUE(source_table,source_key,row_hash));
CREATE INDEX IF NOT EXISTS ix_bronze_history_lookup
 ON bronze.source_record_history(source_table,source_key,ingested_at);

CREATE TABLE IF NOT EXISTS silver.telegram_group(
 group_id bigint PRIMARY KEY,group_name text,region text,dealer text,
 source_kind text,is_active boolean,discovered_at timestamptz,batch_id uuid);
CREATE TABLE IF NOT EXISTS silver.banner_form(
 group_id bigint NOT NULL,message_id bigint NOT NULL,submitted_at timestamptz,
 sender_id bigint,sender_name text,sender_username text,region text,dealer text,form_dealer text,
 outlet_name text,phone text,outlet_type text,latitude numeric(9,6),longitude numeric(9,6),
 gps_status text,parse_status text,product_display text,remark_issues text,raw_text text,
 batch_id uuid,is_reportable_banner boolean NOT NULL DEFAULT true,
 PRIMARY KEY(group_id,message_id));
ALTER TABLE silver.banner_form ADD COLUMN IF NOT EXISTS banner text;
ALTER TABLE silver.banner_form ADD COLUMN IF NOT EXISTS is_canonical_banner boolean NOT NULL DEFAULT false;
ALTER TABLE silver.banner_form ADD COLUMN IF NOT EXISTS canonical_group_id bigint;
ALTER TABLE silver.banner_form ADD COLUMN IF NOT EXISTS canonical_message_id bigint;
ALTER TABLE silver.banner_form ADD COLUMN IF NOT EXISTS is_reportable_banner boolean NOT NULL DEFAULT true;
ALTER TABLE silver.banner_form ADD COLUMN IF NOT EXISTS sender_username text;
CREATE TABLE IF NOT EXISTS silver.banner_detail(
 group_id bigint NOT NULL,message_id bigint NOT NULL,banner_name text NOT NULL,
 quantity integer NOT NULL,original_token text,status text NOT NULL,batch_id uuid,
 PRIMARY KEY(group_id,message_id,banner_name,status));
CREATE TABLE IF NOT EXISTS silver.scrape_coverage(
 track text NOT NULL,group_id bigint NOT NULL,report_date date NOT NULL,
 completed_at timestamptz,batch_id uuid,PRIMARY KEY(track,group_id,report_date));
CREATE INDEX IF NOT EXISTS ix_banner_form_date_dealer ON silver.banner_form(submitted_at,dealer);
CREATE TABLE IF NOT EXISTS silver.banner_target(
 target_month date NOT NULL,region text NOT NULL,dealer_code text NOT NULL,
 banner_target integer NOT NULL CHECK(banner_target>=0),source_sheet text NOT NULL,batch_id uuid,
 PRIMARY KEY(target_month,dealer_code));
-- Offline reverse-geocoding cache. Coordinates are stored at the same
-- six-decimal precision as silver.banner_form, so this joins deterministically
-- without an external map/geocoding service during Power BI refreshes.
CREATE TABLE IF NOT EXISTS silver.coordinate_geography(
 latitude numeric(9,6) NOT NULL,longitude numeric(9,6) NOT NULL,
 province text NOT NULL,district text NOT NULL,commune text NOT NULL,
 commune_code text,resolution_status text NOT NULL,
 resolved_at timestamptz NOT NULL DEFAULT now(),
 PRIMARY KEY(latitude,longitude));
-- Authoritative current Cambodia sales geography from Location_All.xlsx.
-- One row per commune keeps all zero-performance locations available to BI.
CREATE TABLE IF NOT EXISTS silver.cambodia_admin_geography(
 country_code text NOT NULL DEFAULT 'KH',country_name text NOT NULL DEFAULT 'Cambodia',
 province_code text NOT NULL,province_name text NOT NULL,province_name_kh text,
 district_code text NOT NULL,district_name text NOT NULL,district_name_kh text,
 commune_code text PRIMARY KEY,commune_name text NOT NULL,commune_name_kh text,
 commune_district_kh text,dealer_code text,region text,
 source_row integer NOT NULL,source_name text NOT NULL,
 loaded_at timestamptz NOT NULL DEFAULT now());
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS province_name_kh text;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS district_name_kh text;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS commune_name_kh text;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS commune_district_kh text;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS dealer_code text;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS region text;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS source_row integer;
ALTER TABLE silver.cambodia_admin_geography ADD COLUMN IF NOT EXISTS source_name text;
CREATE INDEX IF NOT EXISTS ix_cambodia_admin_province
 ON silver.cambodia_admin_geography(province_code);
CREATE INDEX IF NOT EXISTS ix_cambodia_admin_district
 ON silver.cambodia_admin_geography(district_code);
CREATE INDEX IF NOT EXISTS ix_cambodia_admin_dealer
 ON silver.cambodia_admin_geography(dealer_code);
CREATE TABLE IF NOT EXISTS quarantine.banner_rejection(
 group_id bigint NOT NULL,message_id bigint NOT NULL,banner_token text,status text,
 reason text,batch_id uuid,quarantined_at timestamptz DEFAULT now(),
 PRIMARY KEY(group_id,message_id,banner_token));

CREATE OR REPLACE FUNCTION silver.refresh_from_bronze(p_batch uuid) RETURNS void LANGUAGE plpgsql AS $$
BEGIN
 DELETE FROM silver.telegram_group g WHERE NOT EXISTS (
   SELECT 1 FROM bronze.source_record r WHERE r.source_table='telegram_groups'
     AND (r.payload->>'group_id')::bigint=g.group_id);
 INSERT INTO silver.telegram_group
 SELECT (payload->>'group_id')::bigint,payload->>'group_name',upper(payload->>'region'),
  upper(payload->>'dealer'),coalesce(payload->>'source_kind','EXECUTION'),
  coalesce((payload->>'is_active')::int,1)=1,nullif(payload->>'discovered_at','')::timestamptz,p_batch
 FROM bronze.source_record WHERE source_table='telegram_groups'
   AND coalesce(payload->>'source_kind','EXECUTION') IN ('EXECUTION','BANNER_MAPPING')
 ON CONFLICT(group_id) DO UPDATE SET group_name=excluded.group_name,region=excluded.region,
  dealer=excluded.dealer,source_kind=excluded.source_kind,is_active=excluded.is_active,
  discovered_at=excluded.discovered_at,batch_id=p_batch;

 -- Rebuild current derived forms/details from the synchronized Bronze snapshot
 -- on every refresh. An obsolete brand/status key cannot be removed by an
 -- upsert, even when Bronze correctly removed that key from the source.
 DELETE FROM silver.banner_detail;
 DELETE FROM silver.banner_form;

 -- The supplied monthly exports are authoritative for January-August 2026.
 -- Rebuild only that Silver slice so overlapping raw SQLite records remain in
 -- Bronze for audit but cannot double-count historical quantities in Gold.
 DELETE FROM silver.banner_detail d USING silver.banner_form f
 WHERE d.group_id=f.group_id AND d.message_id=f.message_id
   AND (f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date
       BETWEEN DATE '2026-01-01' AND DATE '2026-08-31';
 DELETE FROM silver.banner_form
 WHERE (submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date
       BETWEEN DATE '2026-01-01' AND DATE '2026-08-31';

 INSERT INTO silver.banner_form(group_id,message_id,submitted_at,sender_id,sender_name,sender_username,region,
  dealer,form_dealer,outlet_name,phone,outlet_type,latitude,longitude,gps_status,parse_status,
  product_display,remark_issues,raw_text,batch_id,banner,is_reportable_banner)
 SELECT (payload->>'group_id')::bigint,(payload->>'message_id')::bigint,
  nullif(payload->>'submitted_at','')::timestamptz,nullif(payload->>'sender_id','')::bigint,
  nullif(trim(payload->>'sender_name'),''),
  nullif(ltrim(trim(payload->>'sender_username'),'@'),''),upper(trim(payload->>'region')),
  upper(trim(payload->>'dealer')),upper(trim(payload->>'form_dealer')),
  nullif(trim(payload->>'outlet_name'),''),
  nullif(regexp_replace(payload->>'phone','[^0-9+]','','g'),''),
  coalesce(nullif(upper(trim(payload->>'outlet_type')),''),'UNKNOWN'),
  nullif(payload->>'latitude','')::numeric,nullif(payload->>'longitude','')::numeric,
  payload->>'gps_status',payload->>'parse_status',payload->>'product_display',
  payload->>'remark_issues',payload->>'raw_text',p_batch,payload->>'original_banner_text',
  coalesce((payload->>'is_reportable_banner')::boolean,true)
 FROM bronze.source_record
 WHERE source_table IN ('clean_jan_jul_banner_forms','clean_august_banner_forms')
    OR (source_table='banner_forms' AND
        (payload->>'submitted_at')::timestamptz AT TIME ZONE 'Asia/Phnom_Penh'
        NOT BETWEEN TIMESTAMP '2026-01-01 00:00:00' AND TIMESTAMP '2026-08-31 23:59:59.999999')
 ON CONFLICT(group_id,message_id) DO UPDATE SET submitted_at=excluded.submitted_at,
  sender_id=excluded.sender_id,
  sender_name=coalesce(excluded.sender_name,silver.banner_form.sender_name),
  sender_username=coalesce(excluded.sender_username,silver.banner_form.sender_username),
  region=excluded.region,
  dealer=excluded.dealer,form_dealer=excluded.form_dealer,outlet_name=excluded.outlet_name,
  phone=excluded.phone,outlet_type=excluded.outlet_type,latitude=excluded.latitude,
  longitude=excluded.longitude,gps_status=excluded.gps_status,parse_status=excluded.parse_status,
  product_display=excluded.product_display,remark_issues=excluded.remark_issues,
  raw_text=excluded.raw_text,banner=excluded.banner,
  is_reportable_banner=excluded.is_reportable_banner,batch_id=p_batch;

 -- Backfill blank display names from any other report by the same Telegram ID.
 -- This repairs old rows where Telethon supplied sender_id but the entity was
 -- not present in the local cache at scrape time.
 WITH known_identity AS (
  SELECT DISTINCT ON (sender_id)
   sender_id,trim(sender_name) AS sender_name
  FROM silver.banner_form
  WHERE sender_id IS NOT NULL AND nullif(trim(sender_name),'') IS NOT NULL
  ORDER BY sender_id,length(trim(sender_name)) DESC,submitted_at DESC
 )
 UPDATE silver.banner_form f
 SET sender_name=k.sender_name
 FROM known_identity k
 WHERE f.sender_id=k.sender_id AND nullif(trim(f.sender_name),'') IS NULL;

 -- Bronze history may contain a resolved profile even when the current SQLite
 -- snapshot has an empty name. Preserve that identity during warehouse loads.
 WITH bronze_identity AS (
  SELECT DISTINCT ON (sender_id) sender_id,sender_name,sender_username
  FROM (
   SELECT nullif(payload->>'sender_id','')::bigint AS sender_id,
          nullif(trim(payload->>'sender_name'),'') AS sender_name,
          nullif(ltrim(trim(payload->>'sender_username'),'@'),'') AS sender_username,
          ingested_at
   FROM bronze.source_record
   WHERE source_table IN ('banner_forms','clean_jan_jul_banner_forms','clean_august_banner_forms')
   UNION ALL
   SELECT nullif(payload->>'sender_id','')::bigint,
          nullif(trim(payload->>'sender_name'),''),
          nullif(ltrim(trim(payload->>'sender_username'),'@'),''),
          ingested_at
   FROM bronze.source_record_history
   WHERE source_table IN ('banner_forms','clean_jan_jul_banner_forms','clean_august_banner_forms')
  ) x
  WHERE sender_id IS NOT NULL AND (sender_name IS NOT NULL OR sender_username IS NOT NULL)
  ORDER BY sender_id,(sender_name IS NOT NULL) DESC,ingested_at DESC
 )
 UPDATE silver.banner_form f
 SET sender_name=coalesce(nullif(trim(f.sender_name),''),b.sender_name),
     sender_username=coalesce(nullif(trim(f.sender_username),''),b.sender_username)
 FROM bronze_identity b
 WHERE f.sender_id=b.sender_id
   AND (nullif(trim(f.sender_name),'') IS NULL
        OR nullif(trim(f.sender_username),'') IS NULL);

 INSERT INTO silver.banner_detail
 SELECT (payload->>'group_id')::bigint,(payload->>'message_id')::bigint,
  upper(trim(payload->>'banner_name')),greatest(coalesce((payload->>'quantity')::int,0),0),
  payload->>'original_token',payload->>'status',p_batch
 FROM bronze.source_record d
 WHERE d.source_table IN ('clean_jan_jul_banner_details','clean_august_banner_details')
    OR (d.source_table='banner_details' AND NOT EXISTS (
        SELECT 1 FROM bronze.source_record f
        WHERE f.source_table='banner_forms'
          AND f.payload->>'group_id'=d.payload->>'group_id'
          AND f.payload->>'message_id'=d.payload->>'message_id'
          AND (f.payload->>'submitted_at')::timestamptz AT TIME ZONE 'Asia/Phnom_Penh'
              BETWEEN TIMESTAMP '2026-01-01 00:00:00' AND TIMESTAMP '2026-08-31 23:59:59.999999'))
 ON CONFLICT(group_id,message_id,banner_name,status) DO UPDATE SET
  quantity=excluded.quantity,original_token=excluded.original_token,batch_id=p_batch;

 -- Promotional Volleyball Cup wording is not a beverage banner. Remove stale
 -- derived Wurkz rows created by older parser versions during every refresh.
 DELETE FROM silver.banner_detail
 WHERE lower(coalesce(original_token,'')) ~ '^\s*wurkz\s+special\s+volleyball\s+cup(?:\s*[:=x]?\s*1)?\s*$';

 INSERT INTO quarantine.banner_rejection(group_id,message_id,banner_token,status,reason,batch_id)
 SELECT (payload->>'group_id')::bigint,(payload->>'message_id')::bigint,
  coalesce(payload->>'original_token',payload->>'banner_name'),payload->>'status',
  CASE WHEN strpos(lower(coalesce(payload->>'original_token','')),
                   'wurkz special volleyball cup') > 0
       THEN 'NOT_BANNER_PROMOTIONAL_ITEM' ELSE 'UNRECOGNIZED_OR_REJECTED' END,p_batch
 FROM bronze.source_record WHERE source_table IN
  ('banner_details','clean_jan_jul_banner_details','clean_august_banner_details') AND
  ((payload->>'status') NOT IN ('OK','SPECIAL') OR
   strpos(lower(coalesce(payload->>'original_token','')),
          'wurkz special volleyball cup') > 0)
 ON CONFLICT(group_id,message_id,banner_token) DO UPDATE SET
  status=excluded.status,reason=excluded.reason,batch_id=p_batch,quarantined_at=now();

 INSERT INTO silver.scrape_coverage
 SELECT payload->>'track',(payload->>'group_id')::bigint,(payload->>'report_date')::date,
  nullif(payload->>'completed_at','')::timestamptz,p_batch
 FROM bronze.source_record WHERE source_table='scrape_coverage'
   AND upper(payload->>'track')='BANNER'
 ON CONFLICT(track,group_id,report_date) DO UPDATE SET
  completed_at=excluded.completed_at,batch_id=p_batch;

 INSERT INTO silver.banner_target(target_month,region,dealer_code,banner_target,source_sheet,batch_id)
 SELECT (payload->>'target_month')::date,upper(payload->>'region'),upper(payload->>'dealer_code'),
  (payload->>'banner_target')::integer,payload->>'source_sheet',p_batch
 FROM bronze.source_record WHERE source_table='banner_targets'
 ON CONFLICT(target_month,dealer_code) DO UPDATE SET region=excluded.region,
  banner_target=excluded.banner_target,source_sheet=excluded.source_sheet,batch_id=p_batch;
END $$;

CREATE TABLE IF NOT EXISTS gold.dim_date(
 date_key integer PRIMARY KEY,full_date date UNIQUE,year smallint,quarter smallint,
 month smallint,month_name text,week smallint,day smallint);
CREATE TABLE IF NOT EXISTS gold.dim_dealer(
 dealer_key bigserial PRIMARY KEY,dealer_code text UNIQUE,region text);
CREATE TABLE IF NOT EXISTS gold.dim_employee(
 employee_key bigserial PRIMARY KEY,telegram_id bigint UNIQUE,employee_name text);
CREATE TABLE IF NOT EXISTS gold.dim_outlet(
 outlet_key bigserial PRIMARY KEY,outlet_natural_key text UNIQUE,outlet_name text,
 phone text,outlet_type text,latitude numeric(9,6),longitude numeric(9,6));
CREATE TABLE IF NOT EXISTS gold.dim_banner(
 banner_key bigserial PRIMARY KEY,banner_name text UNIQUE);
CREATE TABLE IF NOT EXISTS gold.fact_banner_installation(
 group_id bigint,message_id bigint,banner_key bigint REFERENCES gold.dim_banner,
 banner_quantity integer,date_key integer REFERENCES gold.dim_date,
 dealer_key bigint REFERENCES gold.dim_dealer,employee_key bigint REFERENCES gold.dim_employee,
 outlet_key bigint REFERENCES gold.dim_outlet,gps_available boolean,parse_status text,
 batch_id uuid,PRIMARY KEY(group_id,message_id,banner_key));
CREATE INDEX IF NOT EXISTS ix_fact_banner_date_dealer ON gold.fact_banner_installation(date_key,dealer_key);
CREATE TABLE IF NOT EXISTS gold.fact_banner_target(
 target_month_key integer NOT NULL REFERENCES gold.dim_date(date_key),
 dealer_key bigint NOT NULL REFERENCES gold.dim_dealer(dealer_key),
 banner_target integer NOT NULL CHECK(banner_target>=0),source_sheet text,batch_id uuid,
 PRIMARY KEY(target_month_key,dealer_key));

CREATE OR REPLACE VIEW gold.vw_powerbi_data_quality AS
 SELECT b.batch_id,b.load_type,b.status AS batch_status,b.started_at,b.finished_at,
  q.check_name,q.status AS check_status,q.failed_rows,q.checked_at
 FROM control.etl_batch b LEFT JOIN control.data_quality_result q USING(batch_id);
CREATE OR REPLACE VIEW gold.vw_powerbi_reconciliation AS
 SELECT b.started_at,b.load_type,b.status AS batch_status,r.*
 FROM control.reconciliation_result r JOIN control.etl_batch b USING(batch_id);
CREATE OR REPLACE VIEW gold.vw_warehouse_status AS
 SELECT b.batch_id,b.load_type,b.status,b.started_at,b.finished_at,
  extract(epoch FROM (coalesce(b.finished_at,now())-b.started_at))::integer duration_seconds,
  b.source_counts,b.error_message FROM control.etl_batch b ORDER BY b.started_at DESC;

GRANT USAGE ON SCHEMA gold TO PUBLIC;
GRANT SELECT ON ALL TABLES IN SCHEMA gold TO PUBLIC;
