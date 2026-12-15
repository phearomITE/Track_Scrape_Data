-- Banner-only analytical mart. Existing non-Banner objects are left untouched
-- for safe upgrades, but this project's ETL and reporting use only these views.

-- CREATE OR REPLACE VIEW cannot rename or reorder existing PostgreSQL columns.
-- Rebuild only reporting objects so upgrades from the original warehouse,
-- where vw_banner_detail started with "full_date", remain idempotent. This
-- does not remove Bronze/Silver data, dimensions, or fact history.
DROP VIEW IF EXISTS gold.vw_powerbi_banner;
-- Drop child views before their parent so repeated/full migrations remain
-- idempotent on databases created by an earlier project version.
DROP VIEW IF EXISTS gold.vw_banner_reporting;
DROP MATERIALIZED VIEW IF EXISTS gold.mv_daily_banner_performance;
DROP VIEW IF EXISTS gold.vw_banner_detail;
DROP VIEW IF EXISTS gold.vw_banner_form_summary;
DROP VIEW IF EXISTS gold.vw_banner_coverage;
DROP VIEW IF EXISTS gold.vw_banner_freshness;
-- vw_banner_wide changed shape in production (Date and Power BI helper
-- columns were added). CREATE OR REPLACE cannot rename/reorder existing view
-- columns, so an old deployment otherwise keeps the stale schema forever.
DROP VIEW IF EXISTS gold.vw_banner_wide;

CREATE OR REPLACE FUNCTION gold.refresh_banner_dimensions_and_facts(p_batch uuid)
RETURNS void LANGUAGE plpgsql AS $$
BEGIN
 INSERT INTO gold.dim_date
 SELECT to_char(d,'YYYYMMDD')::int,d,extract(year from d),extract(quarter from d),
        extract(month from d),to_char(d,'Mon'),extract(week from d),extract(day from d)
 FROM generate_series('2020-01-01'::date,'2035-12-31'::date,'1 day') d
 ON CONFLICT DO NOTHING;

 INSERT INTO gold.dim_dealer(dealer_code,region)
 SELECT dealer_code,max(region) FROM (
  SELECT dealer AS dealer_code,region FROM silver.banner_form WHERE dealer<>''
  UNION ALL SELECT dealer_code,region FROM silver.banner_target
 ) x GROUP BY dealer_code
 ON CONFLICT(dealer_code) DO UPDATE SET region=excluded.region;

 INSERT INTO gold.dim_employee(telegram_id,employee_name)
 SELECT sender_id,
        coalesce(
         max(nullif(trim(sender_name),'')),
         max('@'||nullif(ltrim(trim(sender_username),'@'),'')),
         'Telegram '||sender_id::text
        )
 FROM silver.banner_form
 WHERE sender_id IS NOT NULL GROUP BY sender_id
 ON CONFLICT(telegram_id) DO UPDATE SET employee_name=
  coalesce(nullif(trim(excluded.employee_name),''),gold.dim_employee.employee_name);

 INSERT INTO gold.dim_outlet(outlet_natural_key,outlet_name,phone,outlet_type,latitude,longitude)
 SELECT md5(concat_ws('|',dealer,coalesce(phone,''),lower(coalesce(outlet_name,'')))),
        max(outlet_name),max(phone),max(outlet_type),max(latitude),max(longitude)
 FROM silver.banner_form GROUP BY dealer,phone,lower(coalesce(outlet_name,''))
 ON CONFLICT(outlet_natural_key) DO UPDATE SET
  outlet_name=excluded.outlet_name,phone=excluded.phone,outlet_type=excluded.outlet_type,
  latitude=coalesce(excluded.latitude,gold.dim_outlet.latitude),
  longitude=coalesce(excluded.longitude,gold.dim_outlet.longitude);

 INSERT INTO gold.dim_banner(banner_name)
 SELECT DISTINCT banner_name FROM silver.banner_detail WHERE banner_name<>''
 ON CONFLICT DO NOTHING;

 -- Silver is the complete current source state. Rebuilding the fact prevents
 -- formerly accepted duplicate messages from remaining after rule upgrades.
 DELETE FROM gold.fact_banner_installation;

 -- Canonical flags are assigned by the same selector used by Excel.
 -- SQL must not apply a second, independently implemented duplicate rule.
 WITH canonical AS (
  SELECT f.*,d.banner_name,d.quantity
  FROM silver.banner_form f JOIN silver.banner_detail d USING(group_id,message_id)
  WHERE f.is_reportable_banner AND f.is_canonical_banner
    AND d.status IN ('OK','SPECIAL')
 )
 INSERT INTO gold.fact_banner_installation
 SELECT f.group_id,f.message_id,b.banner_key,f.quantity,
        to_char(f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh','YYYYMMDD')::int,
        dealer.dealer_key,e.employee_key,o.outlet_key,
        f.latitude IS NOT NULL AND f.longitude IS NOT NULL,f.parse_status,p_batch
 FROM canonical f
 JOIN gold.dim_banner b ON b.banner_name=f.banner_name
 JOIN gold.dim_dealer dealer ON dealer.dealer_code=f.dealer
 LEFT JOIN gold.dim_employee e ON e.telegram_id=f.sender_id
 JOIN gold.dim_outlet o ON o.outlet_natural_key=
   md5(concat_ws('|',f.dealer,coalesce(f.phone,''),lower(coalesce(f.outlet_name,''))))
 ON CONFLICT(group_id,message_id,banner_key) DO UPDATE SET
  banner_quantity=excluded.banner_quantity,date_key=excluded.date_key,
  dealer_key=excluded.dealer_key,employee_key=excluded.employee_key,
  outlet_key=excluded.outlet_key,gps_available=excluded.gps_available,
  parse_status=excluded.parse_status,batch_id=p_batch;

 INSERT INTO gold.fact_banner_target(target_month_key,dealer_key,banner_target,source_sheet,batch_id)
 SELECT to_char(t.target_month,'YYYYMMDD')::integer,d.dealer_key,t.banner_target,t.source_sheet,p_batch
 FROM silver.banner_target t JOIN gold.dim_dealer d ON d.dealer_code=t.dealer_code
 ON CONFLICT(target_month_key,dealer_key) DO UPDATE SET
  banner_target=excluded.banner_target,source_sheet=excluded.source_sheet,batch_id=p_batch;
END $$;

CREATE OR REPLACE VIEW gold.vw_banner_detail AS
SELECT dt.full_date AS report_date,dealer.region,dealer.dealer_code,
       f.group_id,f.message_id,form.sender_id,
       coalesce(nullif(trim(form.sender_name),''),nullif(trim(e.employee_name),''),
                '@'||nullif(ltrim(trim(form.sender_username),'@'),''),
                CASE WHEN form.sender_id IS NOT NULL THEN 'Telegram '||form.sender_id::text END)
        AS employee_name,
       o.outlet_name,o.phone,o.outlet_type,o.latitude,o.longitude,
       CASE WHEN o.latitude IS NOT NULL AND o.longitude IS NOT NULL
            THEN 'https://www.google.com/maps?q='||o.latitude||','||o.longitude END AS open_map,
       b.banner_name,f.banner_quantity,form.product_display,form.remark_issues,
       f.gps_available,f.parse_status
FROM gold.fact_banner_installation f
JOIN gold.dim_date dt USING(date_key)
JOIN gold.dim_dealer dealer USING(dealer_key)
LEFT JOIN gold.dim_employee e USING(employee_key)
JOIN gold.dim_outlet o USING(outlet_key)
JOIN gold.dim_banner b USING(banner_key)
JOIN silver.banner_form form USING(group_id,message_id);

CREATE OR REPLACE VIEW gold.vw_banner_form_summary AS
SELECT (f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date AS report_date,
       f.region,f.dealer,f.group_id,f.message_id,f.sender_id,f.sender_name,
       f.outlet_name,f.phone,f.outlet_type,f.latitude,f.longitude,
       CASE WHEN f.latitude IS NOT NULL AND f.longitude IS NOT NULL
            THEN 'https://www.google.com/maps?q='||f.latitude||','||f.longitude END AS open_map,
       count(d.banner_name) AS banner_types,
       coalesce(sum(d.quantity),0) AS total_banner_quantity,
       f.product_display,f.remark_issues,f.gps_status,f.parse_status
FROM silver.banner_form f LEFT JOIN silver.banner_detail d USING(group_id,message_id)
GROUP BY f.group_id,f.message_id,f.submitted_at,f.region,f.dealer,f.sender_id,
         f.sender_name,f.outlet_name,f.phone,f.outlet_type,f.latitude,f.longitude,
         f.product_display,f.remark_issues,f.gps_status,f.parse_status;

CREATE MATERIALIZED VIEW IF NOT EXISTS gold.mv_daily_banner_performance AS
SELECT report_date,region,dealer_code,count(DISTINCT (group_id,message_id)) AS banner_forms,
       count(DISTINCT outlet_name) AS unique_outlets,sum(banner_quantity) AS banner_quantity,
       count(DISTINCT banner_name) AS banner_types,
       round(100.0*avg(gps_available::int),2) AS gps_completion_pct
FROM gold.vw_banner_detail GROUP BY report_date,region,dealer_code WITH NO DATA;
CREATE UNIQUE INDEX IF NOT EXISTS ux_daily_banner_performance
 ON gold.mv_daily_banner_performance(report_date,dealer_code);

CREATE OR REPLACE VIEW gold.vw_banner_coverage AS
SELECT c.report_date,g.region,g.dealer,c.completed_at
FROM silver.scrape_coverage c JOIN silver.telegram_group g USING(group_id)
WHERE upper(c.track)='BANNER';

CREATE OR REPLACE VIEW gold.vw_banner_freshness AS
SELECT max((submitted_at AT TIME ZONE 'Asia/Phnom_Penh')) AS latest_banner_timestamp,
       max((submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date) AS latest_banner_date,
       count(*) AS total_banner_forms
FROM silver.banner_form;

CREATE OR REPLACE VIEW gold.vw_powerbi_banner AS SELECT * FROM gold.vw_banner_detail;

CREATE OR REPLACE VIEW gold.vw_banner_reporting AS
SELECT d.report_date AS date,d.region,d.dealer_code,d.outlet_name,d.outlet_type,d.phone,
       d.employee_name AS sender_name,f.banner,d.banner_name,d.banner_quantity,
       d.latitude,d.longitude,d.open_map,d.group_id,d.message_id
FROM gold.vw_banner_detail d
JOIN silver.banner_form f USING(group_id,message_id);

CREATE OR REPLACE VIEW gold.vw_duplicate_banner_reports AS
SELECT (f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date report_date,f.region,f.dealer,
 f.outlet_name,f.phone,f.latitude,f.longitude,
 string_agg(d.banner_name||'='||d.quantity||':'||d.status,'|' ORDER BY d.banner_name,d.quantity,d.status) signature,
 f.canonical_message_id kept_message_id,f.message_id duplicate_message_id,
 f.sender_id,f.sender_name,f.submitted_at
FROM silver.banner_form f JOIN silver.banner_detail d USING(group_id,message_id)
WHERE NOT f.is_canonical_banner AND f.canonical_message_id IS NOT NULL
  AND d.status IN ('OK','SPECIAL')
GROUP BY f.group_id,f.message_id;

CREATE OR REPLACE VIEW gold.vw_banner_target_vs_actual AS
WITH actual AS (
 SELECT date_trunc('month',d.full_date)::date target_month,f.dealer_key,
  sum(f.banner_quantity)::bigint actual_banner_quantity
 FROM gold.fact_banner_installation f JOIN gold.dim_date d USING(date_key)
 GROUP BY 1,2
)
SELECT dt.full_date AS target_month,dealer.region,dealer.dealer_code,t.banner_target,
 coalesce(a.actual_banner_quantity,0) actual_banner_quantity,
 coalesce(a.actual_banner_quantity,0)-t.banner_target variance,
 round(100.0*coalesce(a.actual_banner_quantity,0)/nullif(t.banner_target,0),2) achievement_pct,
 t.source_sheet
FROM gold.fact_banner_target t JOIN gold.dim_date dt ON dt.date_key=t.target_month_key
JOIN gold.dim_dealer dealer USING(dealer_key)
LEFT JOIN actual a ON a.target_month=dt.full_date AND a.dealer_key=t.dealer_key;

-- One row per retained report, shaped for Excel/Power BI. The underlying fact
-- already contains only the earliest canonical message after duplicate removal.
CREATE OR REPLACE VIEW gold.vw_banner_wide AS
SELECT dt.full_date AS "Date",dealer.region AS "Region",dealer.dealer_code AS "Dealer",
 o.outlet_name AS "Outlet Name",o.outlet_type AS "Outlet Type",o.phone AS "Phone",
 form.banner AS "Banner",form.latitude AS "Latitude",form.longitude AS "Longitude",
 coalesce(admin.province_name,geo.province) AS "Province",
 coalesce(admin.district_name,geo.district) AS "District",
 coalesce(admin.commune_name,geo.commune) AS "Commune",
 geo.commune_code AS "Commune Code",geo.resolution_status AS "Geography Status",
 CASE WHEN form.latitude IS NOT NULL AND form.longitude IS NOT NULL
      THEN 'https://www.google.com/maps?q='||form.latitude||','||form.longitude END AS "Open Map",
 coalesce(nullif(trim(form.sender_name),''),nullif(trim(e.employee_name),''),
          '@'||nullif(ltrim(trim(form.sender_username),'@'),''),
          CASE WHEN form.sender_id IS NOT NULL THEN 'Telegram '||form.sender_id::text END,
          'Unknown Sender') AS "Sender",form.sender_id AS "Sender ID",
 f.group_id AS "Group ID",f.message_id AS "Message ID",form.raw_text AS "Raw",
 extract(day FROM dt.full_date)::integer AS "Day",to_char(dt.full_date,'Mon') AS "Month",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='CBC'),0)::integer AS "CBC",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='CB 4.4'),0)::integer AS "CB 4.4",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='CB BLACK'),0)::integer AS "CB Black",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='CB LITE'),0)::integer AS "CB Lite",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='C-COLA'),0)::integer AS "C-Cola",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='C-ED'),0)::integer AS "C-ED",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='C-SPORT'),0)::integer AS "C-Sport",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='CB WEDDING'),0)::integer AS "CB Wedding",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='DAZZ'),0)::integer AS "Dazz",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='DAZZ ZERO'),0)::integer AS "DAZZ ZERO",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='EXPREZ'),0)::integer AS "Exprez",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='WURKZ ICE'),0)::integer AS "Wurkz Ice",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='WURKZ'),0)::integer AS "Wurkz",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='WATER'),0)::integer AS "Water",
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name='IZE'),0)::integer AS "IZE",
 -- Keep the physical column name different from the established Power BI
 -- measure [Total Banner]. Power BI rejects a refreshed table when a column
 -- and measure on that same table have the same name.
 coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name IN
  ('CBC','CB 4.4','CB BLACK','CB LITE','C-COLA','C-ED','C-SPORT','CB WEDDING',
   'DAZZ','DAZZ ZERO','EXPREZ','WURKZ ICE','WURKZ','WATER','IZE')),0)::integer
  AS "Banner Quantity",
 CASE WHEN form.latitude IS NOT NULL AND form.longitude IS NOT NULL THEN 1 ELSE 0 END AS "# Outlets",
 1::integer AS "# Reports"
FROM gold.fact_banner_installation f
JOIN gold.dim_date dt USING(date_key)
JOIN gold.dim_dealer dealer USING(dealer_key)
JOIN gold.dim_outlet o USING(outlet_key)
JOIN gold.dim_banner b USING(banner_key)
LEFT JOIN gold.dim_employee e USING(employee_key)
JOIN silver.banner_form form USING(group_id,message_id)
LEFT JOIN silver.coordinate_geography geo
 ON geo.latitude=form.latitude AND geo.longitude=form.longitude
LEFT JOIN silver.cambodia_admin_geography admin
 ON admin.commune_code=geo.commune_code
GROUP BY f.group_id,f.message_id,dealer.region,dealer.dealer_code,o.outlet_name,
 o.outlet_type,o.phone,form.banner,form.latitude,form.longitude,form.sender_name,
 form.sender_username,form.sender_id,e.employee_name,form.raw_text,dt.full_date,
 geo.province,geo.district,geo.commune,geo.commune_code,geo.resolution_status,
 admin.province_name,admin.district_name,admin.commune_name
-- Excel counts outlets/senders only when at least one of the same 15 official
-- beverage Banner columns has quantity > 0. Event/special-only facts remain in
-- Gold detail for audit but are excluded from this Excel/Power BI parity view.
HAVING coalesce(sum(f.banner_quantity) FILTER(WHERE b.banner_name IN
  ('CBC','CB 4.4','CB BLACK','CB LITE','C-COLA','C-ED','C-SPORT','CB WEDDING',
   'DAZZ','DAZZ ZERO','EXPREZ','WURKZ ICE','WURKZ','WATER','IZE')),0) > 0;

CREATE OR REPLACE VIEW gold.vw_cambodia_geography AS
SELECT province_code AS "Province Code",province_name AS "Province",
 province_name_kh AS "Province Khmer",district_code AS "District Code",
 district_name AS "District",district_name_kh AS "District Khmer",
 commune_code AS "Commune Code",commune_name AS "Commune",
 commune_name_kh AS "Commune Khmer",commune_district_kh AS "Commune District Khmer",
 dealer_code AS "Dealer",region AS "Region"
FROM silver.cambodia_admin_geography;

CREATE OR REPLACE VIEW gold.vw_cambodia_geography_coverage AS
WITH expected AS (
 SELECT count(DISTINCT province_code)::integer total_provinces,
        count(DISTINCT district_code)::integer total_districts,
        count(DISTINCT commune_code)::integer total_communes
 FROM silver.cambodia_admin_geography
), covered AS (
 SELECT count(DISTINCT a.province_code)::integer covered_provinces,
        count(DISTINCT a.district_code)::integer covered_districts,
        count(DISTINCT a.commune_code)::integer covered_communes
 FROM silver.cambodia_admin_geography a
 JOIN silver.coordinate_geography g ON g.commune_code=a.commune_code
 WHERE g.resolution_status='RESOLVED'
   AND EXISTS (SELECT 1 FROM silver.banner_form f
               WHERE f.latitude=g.latitude AND f.longitude=g.longitude
                 AND f.is_reportable_banner)
)
SELECT e.*,c.*,
 round(100.0*c.covered_provinces/nullif(e.total_provinces,0),2) province_coverage_pct,
 round(100.0*c.covered_districts/nullif(e.total_districts,0),2) district_coverage_pct,
 round(100.0*c.covered_communes/nullif(e.total_communes,0),2) commune_coverage_pct
FROM expected e CROSS JOIN covered c;

CREATE OR REPLACE FUNCTION gold.refresh_reporting_views() RETURNS void LANGUAGE plpgsql AS $$
BEGIN
 REFRESH MATERIALIZED VIEW gold.mv_daily_banner_performance;
END $$;

GRANT SELECT ON gold.vw_banner_detail,gold.vw_banner_form_summary,
 gold.mv_daily_banner_performance,gold.vw_banner_coverage,gold.vw_banner_freshness,
 gold.vw_banner_reporting,gold.vw_duplicate_banner_reports,gold.vw_banner_target_vs_actual,
 gold.vw_banner_wide,gold.vw_cambodia_geography,
 gold.vw_cambodia_geography_coverage TO PUBLIC;

