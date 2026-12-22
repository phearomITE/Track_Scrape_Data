"""Create a consistent SQLite snapshot, including uncheckpointed WAL records."""
from pathlib import Path
from contextlib import closing
import shutil
import sqlite3
import tempfile


def _backup(source, destination):
    with closing(sqlite3.connect(source.resolve().as_uri()+'?mode=ro', uri=True, timeout=10)) as src:
        with closing(sqlite3.connect(destination)) as dst:
            src.backup(dst)


def snapshot_sqlite(source, destination):
    source, destination = Path(source), Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.unlink(missing_ok=True)
    try:
        _backup(source, destination)
        return 'SQLITE_BACKUP'
    except sqlite3.OperationalError:
        # Windows bind mounts can prevent SQLite from opening read-only WAL
        # databases. Copy a stable DB+WAL pair to writable storage; regenerate
        # SHM there, then use SQLite backup to consolidate that pair.
        destination.unlink(missing_ok=True)
        files = [source, Path(str(source)+'-wal')]
        def state():
            return [(p.stat().st_size,p.stat().st_mtime_ns) if p.exists() else None for p in files]
        for _ in range(3):
            with tempfile.TemporaryDirectory() as directory:
                before = state()
                staged = Path(directory)/source.name
                for path in files:
                    if path.exists():
                        shutil.copy2(path, Path(directory)/path.name)
                if before != state():
                    continue
                _backup(staged, destination)
                return 'STABLE_DB_WAL_COPY'
        raise RuntimeError('SQLite changed while copying DB/WAL. Stop the scrape and retry the warehouse refresh.')


if __name__ == '__main__':
    import argparse
    parser=argparse.ArgumentParser()
    parser.add_argument('source'); parser.add_argument('destination')
    args=parser.parse_args()
    print('SQLite snapshot mode:',snapshot_sqlite(args.source,args.destination))
