"""Fail early when the mounted scraper source predates the requested refresh."""
from datetime import date
from pathlib import Path
import json
import sqlite3


def check_source(path, through):
    required = date.fromisoformat(through)
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(f'Scraper database not found: {path}')
    with sqlite3.connect(path.resolve().as_uri()+'?mode=ro',uri=True) as connection:
        latest = connection.execute('SELECT max(substr(submitted_at,1,10)) FROM banner_forms').fetchone()[0]
    return dict(source=str(path),latest_form_date=latest,expected_through=str(required),
                status='PASS' if latest and date.fromisoformat(latest)>=required else 'FAIL')


if __name__=='__main__':
    import argparse,os
    parser=argparse.ArgumentParser()
    parser.add_argument('--through',required=True)
    parser.add_argument('--source',default=os.getenv('SOURCE_SQLITE_PATH','data/banner_tracking.db'))
    args=parser.parse_args()
    result=check_source(args.source,args.through)
    print(json.dumps(result,indent=2))
    if result['status']!='PASS':
        print('Source predates the requested date. Run the Banner notebook Run All on this project and retry. Check the printed database path.')
        raise SystemExit(2)
