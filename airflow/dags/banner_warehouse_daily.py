from datetime import datetime, timedelta
from airflow import DAG
from airflow.operators.bash import BashOperator

with DAG("banner_warehouse_daily", start_date=datetime(2026,1,1), schedule="15 18 * * *", catchup=False,
         default_args={"retries":2,"retry_delay":timedelta(minutes=5)}, tags=["banner","warehouse"]) as dag:
    scrape_banner = BashOperator(
        task_id="scrape_banner_only",
        bash_command="cd ${BANNER_PROJECT_ROOT} && python main.py scrape_banner_daily",
    )
    load_banner = BashOperator(
        task_id="load_banner_warehouse",
        bash_command="cd ${BANNER_PROJECT_ROOT} && python -m warehouse.etl.run",
    )
    banner_status = BashOperator(
        task_id="banner_warehouse_status",
        bash_command="cd ${BANNER_PROJECT_ROOT} && python -m warehouse.operations status",
    )
    scrape_banner >> load_banner >> banner_status
