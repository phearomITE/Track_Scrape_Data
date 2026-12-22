import sqlite3
from warehouse.etl.run import hash_row, source_rows

def test_hash_stable():
    assert hash_row({"b":2,"a":1}) == hash_row({"a":1,"b":2})

def test_source_incremental():
    con=sqlite3.connect(":memory:"); con.row_factory=sqlite3.Row
    con.execute("create table x(id integer, submitted_at text)")
    con.executemany("insert into x values(?,?)",[(1,"2026-09-01"),(2,"2026-09-02")])
    # Boundary rows are safely re-read; deterministic upserts prevent duplicates.
    assert len(list(source_rows(con,"x","2026-09-01"))) == 2
