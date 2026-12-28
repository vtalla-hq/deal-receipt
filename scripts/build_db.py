"""Load the fact CSVs into DuckDB, then report totals that don't add up and restated figures."""
import sys
from pathlib import Path

import duckdb

ROOT = Path(__file__).resolve().parent.parent


def build(path=":memory:", facts="facts_*.csv"):
    db = duckdb.connect(str(path))
    db.execute((ROOT / "sql" / "schema.sql").read_text(encoding="utf-8"))
    data = (ROOT / "data").as_posix()
    db.execute(f"INSERT INTO source SELECT * FROM read_csv('{data}/sources.csv', header=true, all_varchar=true)")
    db.execute(f"INSERT INTO fact SELECT * FROM read_csv('{data}/{facts}', header=true, all_varchar=true)")
    db.execute(f"INSERT INTO component SELECT * FROM read_csv('{data}/components.csv', header=true, all_varchar=true)")
    return db


def problems(db):
    return db.execute(
        "SELECT * FROM reconciliation WHERE lines_found <> lines_expected OR abs(difference) > 0.001"
    ).fetchall()


def main():
    path = ROOT / "deal_receipt.duckdb"
    path.unlink(missing_ok=True)
    with build(path) as db:
        facts, totals = [db.execute(f"SELECT count(*) FROM {t}").fetchone()[0] for t in ("fact", "reconciliation")]
        bad = problems(db)
        for row in bad:
            print("DOES NOT ADD UP", row)
        for row in db.execute("SELECT * FROM restatement ORDER BY ALL").fetchall():
            print("RESTATED", row)
        print(f"{facts} facts, {totals} printed totals checked, {len(bad)} that do not add up")
    return 1 if bad or not totals else 0


if __name__ == "__main__":
    sys.exit(main())
