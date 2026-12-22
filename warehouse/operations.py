from __future__ import annotations
import argparse
import json
from pathlib import Path
import pandas as pd
from sqlalchemy import create_engine, inspect, text
from warehouse.etl.config import Config
from warehouse.etl.excel_reconciliation import workbook_quantities, warehouse_quantities, compare_quantities

ALLOWED_EXPORTS = {
 "daily_banner":"gold.mv_daily_banner_performance",
 "banner_detail":"gold.vw_banner_detail",
 "banner_forms":"gold.vw_banner_form_summary",
 "banner_coverage":"gold.vw_banner_coverage",
 "banner_freshness":"gold.vw_banner_freshness",
 "data_quality":"gold.vw_powerbi_data_quality",
 "reconciliation":"gold.vw_powerbi_reconciliation",
 "banner_reporting":"gold.vw_banner_reporting",
 "duplicate_reports":"gold.vw_duplicate_banner_reports",
 "target_vs_actual":"gold.vw_banner_target_vs_actual",
 "banner_wide":"gold.vw_banner_wide",
 "cambodia_geography":"gold.vw_cambodia_geography",
 "geography_coverage":"gold.vw_cambodia_geography_coverage",
}

def engine(): return create_engine(Config().database_url, pool_pre_ping=True)

def status():
    db=engine()
    with db.connect() as con:
        freshness=con.execute(text('''SELECT max("Date") latest_date,
            coalesce(sum("Banner Quantity"),0) total_banner
            FROM gold.vw_banner_wide
            WHERE "Date" >= date_trunc('month', timezone('Asia/Phnom_Penh',now()))::date
              AND "Date" < (date_trunc('month', timezone('Asia/Phnom_Penh',now())) + interval '1 month')::date''')).mappings().one()
        latest=con.execute(text("SELECT * FROM gold.vw_warehouse_status LIMIT 10")).mappings().all()
        counts=con.execute(text("""SELECT 'bronze.banner_source_record' object,count(*) total FROM bronze.source_record
        WHERE source_table IN ('telegram_groups','banner_forms','banner_details','scrape_coverage',
          'clean_august_banner_forms','clean_august_banner_details','banner_targets') UNION ALL
        SELECT 'silver.banner_form',count(*) FROM silver.banner_form UNION ALL
        SELECT 'silver.banner_detail',count(*) FROM silver.banner_detail UNION ALL
        SELECT 'gold.fact_banner_installation',count(*) FROM gold.fact_banner_installation UNION ALL
        SELECT 'gold.fact_banner_target',count(*) FROM gold.fact_banner_target""")).all()
    print("\nWAREHOUSE COUNTS")
    print(f"CURRENT MONTH: latest Banner date={freshness['latest_date']} | total={freshness['total_banner']}")
    for name,total in counts: print(f"{name:38} {total:>12,}")
    print("\nLATEST ETL BATCHES")
    if not latest: print("No ETL batch yet. Run the full warehouse load.")
    for row in latest: print(f"{row['started_at']} | {row['load_type']:11} | {row['status']:14} | {row['duration_seconds']} sec")
    db.dispose()

def verify_excel(path):
    expected, start, end = workbook_quantities(path)
    db=engine()
    try:
        with db.connect() as con:
            rows=con.execute(text('''SELECT * FROM gold.vw_banner_wide
                WHERE "Date" BETWEEN :start AND :end'''), {'start':start,'end':end}).mappings().all()
        result=compare_quantities(expected, warehouse_quantities(rows))
        print(json.dumps(dict(file=str(path),date_from=str(start),date_to=str(end),**result),indent=2))
        if result['status']!='PASS':
            raise SystemExit(2)
    finally:
        db.dispose()

def export(name, output):
    object_name=ALLOWED_EXPORTS[name]
    path=Path(output or f"warehouse_exports/{name}.csv"); path.parent.mkdir(parents=True,exist_ok=True)
    db=engine(); pd.read_sql_query(text(f"SELECT * FROM {object_name}"),db).to_csv(path,index=False,encoding="utf-8-sig"); db.dispose()
    print(f"Exported {object_name} -> {path.resolve()}")

def list_objects():
    db=engine(); inspector=inspect(db)
    for schema in ("bronze","silver","gold","control"):
        print(f"\n{schema.upper()}")
        for name in inspector.get_table_names(schema=schema): print(f"  TABLE {schema}.{name}")
        for name in inspector.get_view_names(schema=schema): print(f"  VIEW  {schema}.{name}")
    db.dispose()

if __name__=="__main__":
    parser=argparse.ArgumentParser(description="Warehouse operations")
    sub=parser.add_subparsers(dest="command",required=True)
    sub.add_parser("status"); sub.add_parser("list")
    verify=sub.add_parser('verify-excel'); verify.add_argument('--file',required=True)
    exp=sub.add_parser("export"); exp.add_argument("dataset",choices=sorted(ALLOWED_EXPORTS)); exp.add_argument("--output")
    args=parser.parse_args()
    if args.command=='verify-excel': verify_excel(args.file)
    elif args.command=="status": status()
    elif args.command=="list": list_objects()
    else: export(args.dataset,args.output)
