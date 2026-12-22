from __future__ import annotations

import argparse, hashlib, json, sqlite3, uuid
from pathlib import Path
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine
from .config import Config
from .banner_identity import refresh_banner_identity
from .banner_snapshot import source_banner_totals, compare_banner_totals
from .targets import discover_target_workbooks, read_all_dealer_targets
from .historical_excel import read_banner_history_archive, read_clean_banner_history
from .banner_eligibility import has_meaningful_banner_text
from .geography import refresh_coordinate_geography, refresh_cambodia_admin_geography

SOURCE_SPECS = {
    "telegram_groups": (("group_id",), "discovered_at"),
    "banner_forms": (("group_id", "message_id"), "submitted_at"),
    "banner_details": (("group_id", "message_id", "banner_name", "status"), None),
    "scrape_coverage": (("track", "group_id", "report_date"), "completed_at"),
}

def hash_row(row: dict) -> str:
    return hashlib.sha256(json.dumps(row, sort_keys=True, ensure_ascii=False, default=str).encode()).hexdigest()

def source_key(table: str, row: dict) -> str:
    return "|".join(str(row.get(field, "")) for field in SOURCE_SPECS[table][0])

def source_rows(connection, table, watermark=None):
    if table in SOURCE_SPECS:
        time_column = SOURCE_SPECS[table][1]
    else:
        columns = {row[1] for row in connection.execute(f'PRAGMA table_info("{table}")')}
        time_column = next((name for name in ("submitted_at","sent_at","completed_at","discovered_at","updated_at") if name in columns), None)
    sql, params = f'SELECT * FROM "{table}"', ()
    filters = []
    if table == "telegram_groups":
        filters.append("source_kind IN ('EXECUTION','BANNER_MAPPING')")
    elif table == "scrape_coverage":
        filters.append("upper(track)='BANNER'")
    if watermark and time_column:
        # Re-read the boundary timestamp to avoid losing late rows. Upserts make this safe.
        filters.append(f'"{time_column}" >= ?')
        params = (watermark,)
    if filters:
        sql += " WHERE " + " AND ".join(filters)
    if watermark and time_column:
        sql += f' ORDER BY "{time_column}"'
    if table == "banner_details":
        from banner_tracker.banner_reviews import reviewed_messages, reviewed_detail_rows
        review_forms = []
        for gid, mid in reviewed_messages():
            match = connection.execute("SELECT * FROM banner_forms WHERE group_id=? AND message_id=?", (gid,mid)).fetchone()
            if match is not None: review_forms.append(dict(match))
        yield from reviewed_detail_rows(review_forms, [dict(r) for r in connection.execute(sql,params)])
        return
    for row in connection.execute(sql, params):
        item = dict(row)
        if table == "banner_forms":
            item["is_reportable_banner"] = has_meaningful_banner_text(
                item.get("original_banner_text")
            )
        yield item

def chunks(items, size):
    for start in range(0, len(items), size):
        yield items[start:start + size]

def apply_migrations(engine: Engine):
    sql_dir = Path(__file__).resolve().parents[1] / "sql"
    with engine.begin() as connection:
        for sql_file in sorted(sql_dir.glob("*.sql")):
            # Some Windows editors save SQL as UTF-8 with BOM. psycopg sends
            # that invisible U+FEFF character to PostgreSQL, which then fails
            # at line 1 with ``syntax error at or near ""``. utf-8-sig accepts
            # both BOM and normal UTF-8 files and removes the marker safely.
            sql = sql_file.read_text(encoding="utf-8-sig")
            connection.exec_driver_sql(sql)

def load_bronze(engine, source, batch_id, full, batch_size):
    result = {}
    statement = text("""INSERT INTO bronze.source_record(source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES(:source_table,:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key) DO UPDATE SET source_timestamp=EXCLUDED.source_timestamp,payload=EXCLUDED.payload,row_hash=EXCLUDED.row_hash,batch_id=EXCLUDED.batch_id,ingested_at=now()
      WHERE bronze.source_record.row_hash<>EXCLUDED.row_hash""")
    history_statement = text("""INSERT INTO bronze.source_record_history
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES(:source_table,:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key,row_hash) DO NOTHING""")
    available = {row[0] for row in source.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    with engine.begin() as target:
        for table, (_, time_column) in SOURCE_SPECS.items():
            if table not in available:
                result[table] = {"extracted": 0, "status": "SOURCE_TABLE_MISSING"}; continue
            # A FULL load represents the authoritative current SQLite snapshot.
            # Remove current Bronze rows that no longer exist in SQLite while
            # preserving bronze.source_record_history for non-volatile audit.
            # Without this synchronization, corrected/deleted scraper rows can
            # survive forever and make Gold/Power BI exceed the Excel export.
            if full:
                target.execute(
                    text("DELETE FROM bronze.source_record WHERE source_table=:s"),
                    {"s": table},
                )
            watermark = None
            if not full and time_column:
                watermark = target.execute(text("SELECT watermark_value FROM control.etl_watermark WHERE source_name=:s"), {"s": table}).scalar()
            # Old Banner forms can be repaired without changing submitted_at.
            # Re-read them on incremental runs so Gold/BI cannot stay stale.
            effective_watermark = None if table in {"banner_forms", "telegram_groups"} else watermark
            rows = list(source_rows(source, table, effective_watermark))
            values = [{"source_table":table,"source_key":source_key(table,row),"source_timestamp":row.get(time_column) if time_column else None,
                       "payload":json.dumps(row,ensure_ascii=False,default=str),"row_hash":hash_row(row),"batch_id":batch_id} for row in rows]
            for part in chunks(values, batch_size):
                target.execute(statement, part)
                target.execute(history_statement, part)
            if effective_watermark is None:
                # A complete extraction owns the current key set, including
                # deletions. Upserts alone retain obsolete parser mappings.
                target.execute(text("CREATE TEMP TABLE IF NOT EXISTS etl_current_keys (source_key text PRIMARY KEY) ON COMMIT DROP"))
                target.execute(text("TRUNCATE etl_current_keys"))
                key_values = [{"k": key} for key in {v["source_key"] for v in values}]
                for part in chunks(key_values, batch_size):
                    target.execute(text("INSERT INTO etl_current_keys(source_key) VALUES(:k)"), part)
                target.execute(text("""DELETE FROM bronze.source_record r
                    WHERE r.source_table=:s AND NOT EXISTS (
                        SELECT 1 FROM etl_current_keys k WHERE k.source_key=r.source_key)
                    """), {"s": table})
            maximum = max((str(row.get(time_column)) for row in rows if time_column and row.get(time_column)), default=None)
            if maximum:
                target.execute(text("""INSERT INTO control.etl_watermark(source_name,watermark_value,updated_at,batch_id) VALUES(:s,:w,now(),:b)
                  ON CONFLICT(source_name) DO UPDATE SET watermark_value=EXCLUDED.watermark_value,updated_at=now(),batch_id=EXCLUDED.batch_id"""), {"s":table,"w":maximum,"b":batch_id})
            result[table] = {"extracted":len(rows),"watermark_before":watermark,"watermark_after":maximum or watermark,"status":"OK"}
    return result

def load_banner_targets(engine, workbooks, batch_id, batch_size, default_year=2026):
    workbooks = list(workbooks)
    rows = read_all_dealer_targets(workbooks, default_year=default_year)
    current = text("""INSERT INTO bronze.source_record
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES('banner_targets',:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key) DO UPDATE SET payload=EXCLUDED.payload,
      row_hash=EXCLUDED.row_hash,batch_id=EXCLUDED.batch_id,ingested_at=now()
      WHERE bronze.source_record.row_hash<>EXCLUDED.row_hash""")
    history = text("""INSERT INTO bronze.source_record_history
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES('banner_targets',:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key,row_hash) DO NOTHING""")
    values = [{"source_key": f"{r['target_month']}|{r['dealer_code']}",
               "source_timestamp": r["target_month"], "payload": json.dumps(r),
               "row_hash": hash_row(r), "batch_id": batch_id} for r in rows]
    loaded_months = sorted({row["target_month"] for row in rows})
    with engine.begin() as target:
        # Replace only months supplied by these workbooks. Historical targets
        # already in PostgreSQL remain intact when a later-month workbook is
        # refreshed independently.
        target.execute(
            text("""DELETE FROM bronze.source_record
                    WHERE source_table='banner_targets'
                      AND split_part(source_key, '|', 1) = ANY(:months)"""),
            {"months": loaded_months},
        )
        for part in chunks(values, batch_size):
            target.execute(current, part); target.execute(history, part)
    return {
        "extracted": len(rows),
        "status": "OK",
        "months": loaded_months,
        "workbooks": [workbook.name for workbook in workbooks],
    }

def load_clean_august_history(engine, workbook, batch_id, batch_size):
    forms, details = read_clean_banner_history(workbook)
    statement = text("""INSERT INTO bronze.source_record
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES(:source_table,:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key) DO UPDATE SET source_timestamp=EXCLUDED.source_timestamp,
      payload=EXCLUDED.payload,row_hash=EXCLUDED.row_hash,batch_id=EXCLUDED.batch_id,ingested_at=now()
      WHERE bronze.source_record.row_hash<>EXCLUDED.row_hash""")
    history = text("""INSERT INTO bronze.source_record_history
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES(:source_table,:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key,row_hash) DO NOTHING""")
    datasets = (
        ("clean_august_banner_forms", forms, lambda row: f"{row['group_id']}|{row['message_id']}"),
        ("clean_august_banner_details", details, lambda row: f"{row['group_id']}|{row['message_id']}|{row['banner_name']}|OK"),
    )
    counts = {}
    with engine.begin() as target:
        for source_table, rows, key in datasets:
            target.execute(
                text("DELETE FROM bronze.source_record WHERE source_table=:s"),
                {"s": source_table},
            )
            values = [{
                "source_table": source_table, "source_key": key(row),
                "source_timestamp": row.get("submitted_at"),
                "payload": json.dumps(row, ensure_ascii=False, default=str),
                "row_hash": hash_row(row), "batch_id": batch_id,
            } for row in rows]
            for part in chunks(values, batch_size):
                target.execute(statement, part); target.execute(history, part)
            counts[source_table] = {"extracted": len(rows), "status": "OK"}
    counts["workbook"] = workbook.name
    return counts


def load_early_history(engine, archive, batch_id, batch_size):
    forms, details = read_banner_history_archive(archive)
    statement = text("""INSERT INTO bronze.source_record
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES(:source_table,:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key) DO UPDATE SET source_timestamp=EXCLUDED.source_timestamp,
      payload=EXCLUDED.payload,row_hash=EXCLUDED.row_hash,batch_id=EXCLUDED.batch_id,ingested_at=now()
      WHERE bronze.source_record.row_hash<>EXCLUDED.row_hash""")
    history = text("""INSERT INTO bronze.source_record_history
      (source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at)
      VALUES(:source_table,:source_key,:source_timestamp,CAST(:payload AS jsonb),:row_hash,:batch_id,now())
      ON CONFLICT(source_table,source_key,row_hash) DO NOTHING""")
    datasets = (
        ("clean_jan_jul_banner_forms", forms, lambda row: f"{row['group_id']}|{row['message_id']}"),
        ("clean_jan_jul_banner_details", details, lambda row: f"{row['group_id']}|{row['message_id']}|{row['banner_name']}|OK"),
    )
    counts = {}
    with engine.begin() as target:
        for source_table, rows, key in datasets:
            target.execute(
                text("DELETE FROM bronze.source_record WHERE source_table=:s"),
                {"s": source_table},
            )
            values = [{
                "source_table": source_table, "source_key": key(row),
                "source_timestamp": row.get("submitted_at"),
                "payload": json.dumps(row, ensure_ascii=False, default=str),
                "row_hash": hash_row(row), "batch_id": batch_id,
            } for row in rows]
            for part in chunks(values, batch_size):
                target.execute(statement, part); target.execute(history, part)
            counts[source_table] = {"extracted": len(rows), "status": "OK"}
    counts["archive"] = archive.name
    counts["banner_quantity"] = sum(row["quantity"] for row in details)
    return counts

def transform(engine, batch_id):
    with engine.begin() as connection:
        connection.execute(text("SELECT silver.refresh_from_bronze(:b)"), {"b":batch_id})
    refresh_cambodia_admin_geography(engine, Config().location_workbook)
    # Resolve only new coordinate pairs against the bundled Cambodia commune
    # polygons. The cache makes subsequent incremental loads inexpensive.
    refresh_coordinate_geography(engine)
    with engine.begin() as connection:
        refresh_banner_identity(connection)
        connection.execute(text("SELECT gold.refresh_banner_dimensions_and_facts(:b)"), {"b":batch_id})
        connection.execute(text("SELECT gold.refresh_reporting_views()"))

def reset_silver_current_for_full_load(engine):
    """Clear derived current-state tables before an authoritative FULL rebuild."""
    with engine.begin() as connection:
        connection.execute(text("DELETE FROM silver.banner_detail"))
        connection.execute(text("DELETE FROM silver.banner_form"))
        connection.execute(text("DELETE FROM silver.scrape_coverage"))
        connection.execute(text("DELETE FROM silver.banner_target"))
        connection.execute(text("DELETE FROM silver.telegram_group"))

def open_sqlite_source(config: Config):
    """Open the live scraper DB, or an empty source for history-only loads.

    The January-July archive and August workbook are bundled independently of
    the Telegram SQLite database.  A fresh installation must therefore be able
    to build Bronze/Silver/Gold from those files before the first live scrape.
    Missing live tables are already handled by ``load_bronze`` and are not
    deleted from Bronze, so a temporary missing DB also preserves prior live
    data.
    """
    if config.source_sqlite.exists():
        source = sqlite3.connect(config.source_sqlite)
        mode = "LIVE_SQLITE"
    elif config.allow_missing_sqlite_source:
        source = sqlite3.connect(":memory:")
        mode = "HISTORY_ONLY_NO_SQLITE"
        print(
            "WARNING: Live SQLite source was not found at "
            f"{config.source_sqlite.resolve()}. Continuing with the bundled "
            "January-July archive and August workbook."
        )
    else:
        raise FileNotFoundError(
            f"SQLite source not found: {config.source_sqlite.resolve()}"
        )
    source.row_factory = sqlite3.Row
    return source, mode

QUALITY_CHECKS = {
 "jan_jul_history_form_count":'''SELECT abs(count(*)-11288)
   FROM bronze.source_record WHERE source_table='clean_jan_jul_banner_forms' ''',
 "jan_jul_history_detail_control":'''SELECT CASE WHEN count(*)=11904
      AND coalesce(sum((payload->>'quantity')::integer),0)=11965 THEN 0 ELSE 1 END
   FROM bronze.source_record WHERE source_table='clean_jan_jul_banner_details' ''',
 "jan_jul_month_coverage":'''SELECT count(*) FROM generate_series(1,7) m
   WHERE NOT EXISTS (
    SELECT 1 FROM silver.banner_form f
    WHERE extract(year FROM f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')=2026
      AND extract(month FROM f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')=m
   )''',
 "banner_dealer_required":"SELECT count(*) FROM silver.banner_form WHERE dealer IS NULL OR dealer=''",
 "banner_sender_identity_required":'''SELECT count(*) FROM silver.banner_form
   WHERE nullif(trim(sender_name),'') IS NULL
     AND nullif(trim(sender_username),'') IS NULL
     AND sender_id IS NULL''',
 "powerbi_sender_not_blank":'''SELECT count(*) FROM gold.vw_banner_wide
   WHERE nullif(trim("Sender"),'') IS NULL''',
 "banner_date_required":"SELECT count(*) FROM silver.banner_form WHERE submitted_at IS NULL",
 "banner_coordinates_valid":"SELECT count(*) FROM silver.banner_form WHERE (latitude IS NULL)<>(longitude IS NULL) OR latitude NOT BETWEEN -90 AND 90 OR longitude NOT BETWEEN -180 AND 180",
 "powerbi_geography_required":'''SELECT count(*) FROM gold.vw_banner_wide
   WHERE "Latitude" IS NOT NULL AND "Longitude" IS NOT NULL
     AND (nullif(trim("Province"),'') IS NULL
       OR nullif(trim("District"),'') IS NULL
       OR nullif(trim("Commune"),'') IS NULL)''',
 "location_hierarchy_control_totals":'''SELECT CASE WHEN
      count(DISTINCT province_code)=25
      AND count(DISTINCT district_code)=210
      AND count(DISTINCT commune_code)=1652
    THEN 0 ELSE 1 END FROM silver.cambodia_admin_geography''',
 "banner_quantity_nonnegative":"SELECT count(*) FROM silver.banner_detail WHERE quantity<0",
 "banner_fact_keys_complete":"SELECT count(*) FROM gold.fact_banner_installation WHERE date_key IS NULL OR dealer_key IS NULL OR outlet_key IS NULL OR banner_key IS NULL",
 "gold_banner_identity_matches_excel":"SELECT count(*) FROM gold.fact_banner_installation i JOIN silver.banner_form f USING(group_id,message_id) WHERE NOT f.is_canonical_banner",
 "duplicate_banner_fact":"SELECT count(*) FROM (SELECT 1 FROM gold.fact_banner_installation GROUP BY group_id,message_id,banner_key HAVING count(*)>1)x",
 "target_required":"SELECT count(*) FROM silver.banner_target WHERE dealer_code='' OR region='' OR banner_target<0",
 "target_jan_oct_2026_month_coverage":'''SELECT count(*)
   FROM generate_series(1,10) AS expected(month_number)
   WHERE NOT EXISTS (
     SELECT 1 FROM silver.banner_target target
     WHERE extract(year FROM target.target_month)=2026
       AND extract(month FROM target.target_month)=expected.month_number
   )''',
 "volleyball_cup_not_banner":"SELECT count(*) FROM silver.banner_detail WHERE strpos(lower(coalesce(original_token,'')),'wurkz special volleyball cup')>0",
 "powerbi_wide_total_matches_official_brands":'''SELECT count(*) FROM gold.vw_banner_wide
   WHERE "Banner Quantity" <> "CBC"+"CB 4.4"+"CB Black"+"CB Lite"+"C-Cola"+
    "C-ED"+"C-Sport"+"CB Wedding"+"Dazz"+"DAZZ ZERO"+"Exprez"+
    "Wurkz Ice"+"Wurkz"+"Water"+"IZE"''',
 "non_reportable_banner_excluded_from_gold":'''SELECT count(*)
   FROM gold.fact_banner_installation i
   JOIN silver.banner_form f USING(group_id,message_id)
   WHERE NOT f.is_reportable_banner''',
}

def quality(engine, batch_id):
    output=[]
    with engine.begin() as connection:
        for name, sql in QUALITY_CHECKS.items():
            failed=int(connection.execute(text(sql)).scalar_one()); status="PASS" if failed==0 else "FAIL"
            connection.execute(text("INSERT INTO control.data_quality_result(batch_id,check_name,status,failed_rows) VALUES(:b,:n,:s,:f)"), {"b":batch_id,"n":name,"s":status,"f":failed})
            output.append({"check":name,"status":status,"failed_rows":failed})
    return output

def reconcile(engine, source, batch_id):
    mappings={
        "integrated_banner_forms": (
            """SELECT count(*) FROM bronze.source_record
               WHERE source_table IN ('clean_jan_jul_banner_forms','clean_august_banner_forms')
                  OR (source_table='banner_forms' AND
                      (payload->>'submitted_at')::timestamptz AT TIME ZONE 'Asia/Phnom_Penh'
                      NOT BETWEEN TIMESTAMP '2026-01-01 00:00:00'
                          AND TIMESTAMP '2026-08-31 23:59:59.999999')""",
            "SELECT count(*) FROM silver.banner_form",
        ),
        "integrated_banner_details": (
            """SELECT count(*) FROM bronze.source_record d
               WHERE (d.source_table IN ('clean_jan_jul_banner_details','clean_august_banner_details')
                  OR (d.source_table='banner_details' AND NOT EXISTS (
                      SELECT 1 FROM bronze.source_record f
                      WHERE f.source_table='banner_forms'
                        AND f.payload->>'group_id'=d.payload->>'group_id'
                        AND f.payload->>'message_id'=d.payload->>'message_id'
                        AND (f.payload->>'submitted_at')::timestamptz AT TIME ZONE 'Asia/Phnom_Penh'
                            BETWEEN TIMESTAMP '2026-01-01 00:00:00'
                                AND TIMESTAMP '2026-08-31 23:59:59.999999')))
                 AND strpos(lower(coalesce(d.payload->>'original_token','')),
                            'wurkz special volleyball cup')=0""",
            "SELECT count(*) FROM silver.banner_detail",
        ),
        "scrape_coverage": (
            "SELECT count(*) FROM bronze.source_record WHERE source_table='scrape_coverage'",
            "SELECT count(*) FROM silver.scrape_coverage WHERE upper(track)='BANNER'",
        ),
    }
    output=[]
    with engine.begin() as connection:
        for source_table,(source_sql,target_sql) in mappings.items():
            source_count=int(connection.execute(text(source_sql)).scalar_one())
            target_count=int(connection.execute(text(target_sql)).scalar_one())
            difference=target_count-source_count; status="PASS" if difference==0 else "FAIL"
            connection.execute(text("""INSERT INTO control.reconciliation_result(batch_id,source_object,target_object,source_count,target_count,difference,status)
              VALUES(:b,:s,:t,:sc,:tc,:d,:status)"""), {"b":batch_id,"s":source_table,"t":target_sql,"sc":source_count,"tc":target_count,"d":difference,"status":status})
            output.append({"source":source_table,"target":target_sql,"source_count":source_count,"target_count":target_count,"difference":difference,"status":status})
        if {"banner_forms", "banner_details", "telegram_groups"}.issubset(
            {row[0] for row in source.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        ):
            expected = source_banner_totals(source)
            actual = {(str(row[0]), row[1]): int(row[2]) for row in connection.execute(text('''
                SELECT "Date", "Dealer", SUM("Banner Quantity")
                FROM gold.vw_banner_wide WHERE "Date" >= DATE '2026-09-01'
                GROUP BY "Date", "Dealer"
            '''))}
            comparison = compare_banner_totals(expected, actual)
            connection.execute(text("""INSERT INTO control.reconciliation_result
                (batch_id,source_object,target_object,source_count,target_count,difference,status)
                VALUES(:b,'live_banner_quantities','gold.vw_banner_wide',:sc,:tc,:d,:status)"""),
                {"b": batch_id, "sc": comparison["source_count"], "tc": comparison["target_count"],
                 "d": comparison["difference"], "status": comparison["status"]})
            output.append(dict(source="live_banner_quantities", target="gold.vw_banner_wide", **comparison))
    return output

def run(full=False):
    config=Config(); batch_id=str(uuid.uuid4())
    engine=create_engine(config.database_url,pool_pre_ping=True); apply_migrations(engine)
    with engine.begin() as connection:
        connection.execute(text("INSERT INTO control.etl_batch(batch_id,pipeline_name,load_type,status,started_at) VALUES(:b,'banner_warehouse',:l,'RUNNING',now())"), {"b":batch_id,"l":"FULL" if full else "INCREMENTAL"})
    source, source_mode = open_sqlite_source(config)
    try:
        # Keep extraction and quantity reconciliation on the same SQLite
        # snapshot even if new Telegram reports arrive during the ETL.
        source.execute("BEGIN")
        counts=load_bronze(engine,source,batch_id,full,config.batch_size)
        counts["live_sqlite_source"] = {
            "status": source_mode,
            "path": str(config.source_sqlite),
        }
        target_workbooks = discover_target_workbooks(
            config.target_workbook,
            config.target_history_directory,
        )
        counts["banner_targets"]=load_banner_targets(
            engine,target_workbooks,batch_id,config.batch_size,
            default_year=config.target_default_year
        )
        counts["clean_jan_jul_history"]=load_early_history(
            engine,config.early_history_archive,batch_id,config.batch_size
        )
        counts["clean_august_history"]=load_clean_august_history(
            engine,config.august_history_workbook,batch_id,config.batch_size
        )
        if full:
            reset_silver_current_for_full_load(engine)
        transform(engine,batch_id)
        checks=quality(engine,batch_id); reconciliation=reconcile(engine,source,batch_id)
        status="SUCCESS" if all(x["status"]=="PASS" for x in checks+reconciliation) else "QUALITY_FAILED"
        with engine.begin() as connection:
            connection.execute(text("UPDATE control.etl_batch SET status=:s,finished_at=now(),source_counts=CAST(:c AS jsonb) WHERE batch_id=:b"), {"s":status,"c":json.dumps(counts),"b":batch_id})
        result={"batch_id":batch_id,"load_type":"FULL" if full else "INCREMENTAL","status":status,"sources":counts,"quality":checks,"reconciliation":reconciliation}
        print(json.dumps(result,indent=2,ensure_ascii=False))
        if status!="SUCCESS": raise SystemExit(2)
        return result
    except BaseException as exc:
        if not isinstance(exc,SystemExit):
            with engine.begin() as connection:
                connection.execute(text("UPDATE control.etl_batch SET status='FAILED',finished_at=now(),error_message=:e WHERE batch_id=:b"), {"e":str(exc)[:4000],"b":batch_id})
        raise
    finally:
        source.close(); engine.dispose()

if __name__=="__main__":
    parser=argparse.ArgumentParser(); parser.add_argument("--full",action="store_true"); run(parser.parse_args().full)
