from __future__ import annotations

import sys
from pathlib import Path

# Direct execution starts Python inside scripts/. Add the repository root so
# `warehouse` is importable on Windows from any working directory.
PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from sqlalchemy import create_engine, text
from warehouse.etl.config import Config


def main() -> int:
    config = Config()
    try:
        engine = create_engine(config.database_url, pool_pre_ping=True)
        with engine.connect() as connection:
            database, user, version = connection.execute(
                text("SELECT current_database(), current_user, version()")
            ).one()
            schemas = connection.execute(
                text("SELECT schema_name FROM information_schema.schemata "
                     "WHERE schema_name IN ('control','bronze','silver','gold') "
                     "ORDER BY schema_name")
            ).scalars().all()
        print("POSTGRESQL CONNECTION: OK")
        print(f"Database : {database}")
        print(f"User     : {user}")
        print(f"Version  : {version.split(',')[0]}")
        print(f"Schemas  : {', '.join(schemas) if schemas else 'not initialized'}")
        return 0 if len(schemas) == 4 else 2
    except Exception as exc:
        print("POSTGRESQL CONNECTION: FAILED", file=sys.stderr)
        print(str(exc), file=sys.stderr)
        print("Check Docker Desktop, .env password, and port 5436.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
