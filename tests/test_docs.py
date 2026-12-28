"""The figures in the README and docs are the workbook's, so a rebuilt workbook can't leave them behind."""
from pathlib import Path

import pytest

from scripts import figures

ROOT = Path(__file__).resolve().parent.parent
F = figures.load()
README, RESULTS, DEFEND = "README.md", "docs/RESULTS.md", "docs/DEFEND.md"


def peers(sheet, row, style):
    return [style.format(F[sheet, row, column]) for column in ("BCE", "TELUS", "Average")]


def one(style, *keys):
    return [style.format(*(F[key] for key in keys))]


TESTS = {row: peers("Receipt", row, "{:,.0f}") for row in ("cost_test", "margin_test")}
RETURNS = {row: peers("Receipt", row, "{:.1%}") for row in (
    "deal_return", "deal_return_full_depreciation", "deal_return_outage")}
FIGURES = [
    *((README, " | ".join(f"${text} million" for text in row)) for row in TESTS.values()),
    *((name, " | ".join(row)) for name in (README, RESULTS) for row in RETURNS.values()),
    *((RESULTS, " | ".join(row)) for row in TESTS.values()),
    *((RESULTS, " | ".join(peers("Receipt", row, "{:,.0f}"))) for row in ("cable_cost_test", "margin_test_outage")),
    *((name, text) for name in (README, DEFEND) for text in one("${:.2f}", (
        "Receipt", "eps_adjusted_with_depreciation", "figure_2024"))),
    *((RESULTS, text) for text in one("| Price | {:,.0f} |", ("Receipt", "price", "Average"))),
    *((RESULTS, text) for row in ("revenue", "ebitda") for text in one(
        "| {:,.0f} | {:,.0f} |", ("Forecast", row, "without_wireless"), ("Forecast", row, "actual"))),
    *((RESULTS, text) for text in one(
        "| {:,.0f} | {:,.0f} |", ("Forecast", "finance_costs", "forecast"), ("Forecast", "finance_costs", "actual"))),
    *((RESULTS, text) for text in one(
        "| ${:.2f} | ${:.2f} |", ("Forecast", "eps", "forecast"), ("Forecast", "eps", "actual"))),
    *((name, text) for name in (RESULTS, DEFEND) for row in ("synergies_needed", "synergies_needed_multiple")
      for text in one("{:,.0f}", ("Returns", row, "2019A"))),
    *((name, text) for name in (RESULTS, DEFEND) for text in one("{:,.0f}", ("Deal", "goodwill", "Value"))),
    *((name, text) for name in (RESULTS, DEFEND) for row in ("accretion", "accretion_no_synergies")
      for text in one("{:.1%}", ("Accretion", row, "2024E"))),
    (DEFEND, f"fall {-F['Accretion', 'accretion', '2022E']:.1%}"),
]


@pytest.mark.parametrize(("name", "text"), FIGURES)
def test_a_figure_in_a_document_is_the_workbooks(name, text):
    assert text in (ROOT / name).read_text(encoding="utf-8")
