# Reconciliation

Each ETL batch compares SQLite Banner forms, details, and coverage with Silver.
Results are stored in `control.reconciliation_result`. Target ingestion is
validated independently: 65 dealers per supplied month, no total rows, and no
negative targets.
