#!/bin/sh
set -eu

# Compose replaces CMD when arguments follow the service name. Treat option
# arguments as ETL options instead of trying to execute '--full' as a program.
# Explicit commands (status, verification, Python, shell) remain unchanged.
if [ "$#" -eq 0 ] || [ "${1#-}" != "$1" ]; then
  set -- python -m warehouse.etl.run "$@"
fi

# SQLite locking on a Windows read-only bind mount can fail even for SELECT.
# Use SQLite backup so records in a live WAL are included in the snapshot.
if [ -f /source/banner_tracking.db ]; then
  python -m warehouse.sqlite_snapshot /source/banner_tracking.db /tmp/banner_tracking.db
  export SOURCE_SQLITE_PATH=/tmp/banner_tracking.db
fi

exec "$@"
