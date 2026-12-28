import csv

import pytest

from scripts import build_db
from scripts.verify_facts import ROOT, printed_on


@pytest.fixture
def db():
    with build_db.build() as connection:
        yield connection


def test_printed_totals_add_up(db):
    assert db.execute("SELECT count(*) FROM reconciliation").fetchone()[0] >= 32
    assert build_db.problems(db) == []


def test_a_wrong_figure_is_caught(db):
    db.execute("UPDATE fact SET value = value + 1 WHERE entity='Shaw' AND line='goodwill' AND period='FY2020'")
    assert [row[2] for row in build_db.problems(db)] == ["total_assets"]


def test_a_missing_line_is_caught(db):
    db.execute("DELETE FROM fact WHERE entity='Shaw' AND line='derivatives_current' AND period='FY2019'")
    assert [row[2] for row in build_db.problems(db)] == ["total_current_liabilities"]


def test_every_fact_has_a_document_and_page():
    with open(ROOT / "data" / "sources.csv", newline="", encoding="utf-8") as f:
        docs = {row["doc_id"]: row for row in csv.DictReader(f)}
    for name in (ROOT / "data").glob("facts_*.csv"):
        stage = "announcement" if "announcement" in name.name else "later"
        with open(name, newline="", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                assert docs[row["doc_id"]]["stage"] == stage, row
                assert docs[row["doc_id"]]["url"].startswith("https://")
                assert int(row["pdf_page"]) > 0 and row["unit"] and row["printed_as"], row


def test_figure_match_respects_digit_boundaries():
    assert printed_on("Goodwill 280 280", "280")
    assert not printed_on("Total 2,280", "280")
    assert not printed_on("Total 280,000", "280")
