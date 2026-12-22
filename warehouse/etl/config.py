from dataclasses import dataclass
import os
from pathlib import Path
from dotenv import load_dotenv
from sqlalchemy.engine import URL

load_dotenv()

@dataclass(frozen=True)
class Config:
    source_sqlite: Path = Path(os.getenv("SOURCE_SQLITE_PATH", "data/banner_tracking.db"))
    target_workbook: Path = Path(os.getenv("TARGET_WORKBOOK_PATH", "reference/Target_Banner_By_Dealer.xlsx"))
    target_history_directory: Path = Path(os.getenv(
        "TARGET_HISTORY_DIRECTORY",
        "reference/targets",
    ))
    target_default_year: int = int(os.getenv("TARGET_DEFAULT_YEAR", "2026"))
    august_history_workbook: Path = Path(os.getenv(
        "AUGUST_HISTORY_WORKBOOK_PATH",
        "reference/All Banner Tracking-01 to 31-Aug-2026.xlsx",
    ))
    early_history_archive: Path = Path(os.getenv(
        "EARLY_HISTORY_ARCHIVE_PATH",
        "reference/01-07.Banner_26.zip",
    ))
    location_workbook: Path = Path(os.getenv(
        "LOCATION_WORKBOOK_PATH",
        "reference/Location_All.xlsx",
    ))
    batch_size: int = int(os.getenv("ETL_BATCH_SIZE", "5000"))
    allow_missing_sqlite_source: bool = os.getenv(
        "ALLOW_MISSING_SQLITE_SOURCE", "true"
    ).strip().lower() in {"1", "true", "yes", "y", "on"}

    @property
    def database_url(self):
        override = os.getenv("DATABASE_URL")
        if override:
            return override
        return URL.create(
            "postgresql+psycopg",
            username=os.getenv("POSTGRES_USER", "postgres"),
            password=os.getenv("POSTGRES_PASSWORD", "change_me"),
            host=os.getenv("POSTGRES_HOST", "127.0.0.1"),
            port=int(os.getenv("POSTGRES_PORT", "5436")),
            database=os.getenv("POSTGRES_DB", "Data_Warehouse"),
        )
