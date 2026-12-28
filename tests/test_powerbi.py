"""The Power BI tables in git are the workbook's figures. The measures need Excel: scripts/build_powerbi.py tests them."""
import csv

import pytest

from scripts import build_powerbi, figures

TABLES = build_powerbi.tables(figures.load())


@pytest.mark.parametrize("name", TABLES)
def test_a_table_matches_the_workbook(name):
    header, rows = TABLES[name]
    with open(build_powerbi.OUT / f"{name}.csv", newline="", encoding="utf-8") as f:
        saved = list(csv.reader(f))
    assert saved[0] == list(header)
    assert len(saved) == len(rows) + 1 > 1
    for line, row in zip(saved[1:], rows, strict=True):
        for text, value in zip(line, row, strict=True):
            assert float(text) == pytest.approx(value, abs=1e-9) if isinstance(value, int | float) else text == value


def test_every_measure_is_tested():
    assert {name for name, _ in build_powerbi.expected(figures.load())} == set(build_powerbi.measures())
