.PHONY: up full incremental status test down
up:
	docker compose up -d postgres
full:
	docker compose --profile etl run --rm warehouse-etl --full
incremental:
	docker compose --profile etl run --rm warehouse-etl
status:
	docker compose --profile etl run --rm warehouse-status
test:
	python -m unittest discover -s tests -p 'test_*.py'
down:
	docker compose down
