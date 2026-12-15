from __future__ import annotations

import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from sqlalchemy import create_engine

from warehouse.etl.config import Config
from warehouse.etl.run import apply_migrations


def main() -> None:
    engine = create_engine(Config().database_url, pool_pre_ping=True)
    try:
        apply_migrations(engine)
    finally:
        engine.dispose()
    print("WAREHOUSE MIGRATIONS: OK")


if __name__ == "__main__":
    main()
