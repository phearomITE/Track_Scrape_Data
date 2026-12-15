FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1

WORKDIR /app

COPY requirements-warehouse.txt ./
RUN pip install --no-cache-dir -r requirements-warehouse.txt

COPY warehouse ./warehouse

# Files required by the warehouse ETL.
COPY banner_tracker/__init__.py \
     banner_tracker/commune.py \
     banner_tracker/groups.py \
     banner_tracker/banner_identity.py \
     banner_tracker/outlet_gps.py \
     ./banner_tracker/

COPY reference ./reference

COPY warehouse/docker-entrypoint.sh /usr/local/bin/warehouse-entrypoint
RUN chmod 755 /usr/local/bin/warehouse-entrypoint

RUN useradd --create-home --uid 10001 warehouse
USER warehouse

ENTRYPOINT ["warehouse-entrypoint"]
CMD ["python", "-m", "warehouse.etl.run"]