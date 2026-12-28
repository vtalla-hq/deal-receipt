"""Compare a workbook's saved values with the recomputation. Exits 1 on any miss.

Usage: uv run python checker/compare.py [path]

Without a path it checks the frozen announcement-day workbook. A workbook under model/final, or one that holds any of
the final sheets, must match on those too.
"""
import sys
from itertools import dropwhile, pairwise, takewhile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from checker import receipt, recompute

WORKBOOK = ROOT / "model" / "announcement" / "deal_receipt_2021.xlsx"
HEADER_ROW = 4
CLOSING = ["Rogers", "Shaw", "Adjustments", "Closing"]
AMOUNT, RATIO = 0.001, 0.000001
# Everything else is CAD millions. Share counts get the tight tolerance too: the contract doesn't name one for them.
RATIOS = {
    "eps", "shares", "discount_factor", "cost_of_equity_cibc", "wacc_cibc", "cost_of_equity_td", "wacc_td", "wacc",
    "growth", "implied_growth", "diluted_shares", "value_per_share", "value_per_share_multiple", "multiple_low",
    "multiple_median", "multiple_average", "multiple_high", "value_per_share_low", "value_per_share_median",
    "value_per_share_high", "deal_multiple", "new_shares", "issue_price", "leverage", "leverage_closing", "eps_alone",
    "eps_merged", "accretion", "eps_cash_merged", "accretion_cash", "eps_no_synergies", "accretion_no_synergies",
    "return_on_deal", "cost_of_capital", "accretion_2022E", "accretion_2023E", "accretion_2024E", "leverage_2024E",
    "return_2024E", "leverage_2020", "payout",
    # The final sheets
    "cost_growth", "ebitda_growth", "margin_change", "margin", "payout_net_income", "payout_free_cash_flow",
    "return_on_capital", "difference_share", "actual_margin", "actual_eps", "actual_eps_adjusted",
    "actual_cash_flow_per_share", "actual_leverage", "actual_return_on_capital", "actual_borrowing_rate",
    "eps_reported", "eps_adjusted", "cash_flow_per_share", "rating", "deal_return", "deal_return_2025",
    "deal_return_full_depreciation", "deal_return_outage", "deal_return_consent_fees",
    "deal_return_new_depreciation", "eps_adjusted_with_depreciation",
    "cost_of_capital_low", "cost_of_capital_high", "model_return_on_deal",
    "borrowing_rate_2024",
}
# Words in a grid's printed "Across:" and "Down:" headers, and the adder that axis moves.
AXES = {"cost of capital": "wacc_add", "growth": "growth_add", "synergy": "synergy_add", "deal debt": "debt_rate_add"}
# The printed column headers of the two one-way tables, in the order recompute returns the figures.
TABLES = {
    ("Net value, growth", "Net value, multiple", "Synergies needed, growth", "Synergies needed, multiple"):
        recompute.cost_of_capital_table,
    ("With synergies", "Without synergies"): recompute.debt_rate_table,
}


def text(value):
    return str(value).strip() if value is not None else ""


class Comparison:
    def __init__(self):
        self.compared = 0
        self.largest = {AMOUNT: (0.0, "none"), RATIO: (0.0, "none")}
        self.misses = []

    def number(self, where, row, found, expected):
        if not is_number(found):
            self.misses.append(f"{where}: found {found!r}, expected {expected:.6f}")
            return
        self.compared += 1
        tolerance = RATIO if row in RATIOS else AMOUNT
        difference = abs(found - expected)
        self.largest[tolerance] = max(self.largest[tolerance], (difference, where))
        if not difference <= tolerance:
            self.misses.append(f"{where}: found {found:.6f}, expected {expected:.6f}, off by {difference:.6f}")

    def words(self, where, found, expected):
        self.compared += 1
        if text(found) != expected:
            self.misses.append(f"{where}: found {found!r}, expected {expected!r}")


def compare_sheet(result, name, rows, expected):
    ids = {}
    for number, row in enumerate(rows):
        if text(row[0]):
            ids.setdefault(text(row[0]), []).append(number)
    years = {text(cell): place for place, cell in enumerate(rows[HEADER_ROW - 1])} if len(rows) >= HEADER_ROW else {}
    first_closing = min((n for key, places in ids.items() if key.startswith("closing_") for n in places), default=0)
    # The header may carry a year, as in "Rogers 2021E".
    closing = next((row for row in ([text(c).split(" ")[0] for c in r] for r in reversed(rows[:first_closing]))
                    if set(CLOSING) <= set(row)), [])
    for column, values in expected.items():
        if column == "value":
            place = 3
        elif column in CLOSING:
            place = closing.index(column) if closing else None
        else:
            place = years.get(column)
        for row, value in values.items():
            where = f"{name} {row} {column}"
            found = ids.get(row, [])
            if len(found) != 1:
                result.misses.append(f"{where}: {'row id is used twice' if found else 'missing row'}")
            elif place is None:
                result.misses.append(f"{where}: missing column")
            else:
                cells = rows[found[0]]
                result.number(where, row, cells[place] if place < len(cells) else None, value)


def compare_scenarios(result, rows, inp):
    header = next((n for n, row in enumerate(rows) if "accretion_2022E" in map(text, row)), None)
    if header is None:
        result.misses.append("Scenarios: no header row")
        return
    places = {text(cell): place for place, cell in enumerate(rows[header])}
    for number, values in recompute.scenario_table(inp).items():
        name = inp.scenarios[number]["name"]
        row = next((r for r in rows[header + 1:] if r[0] == number and text(r[1]) == name), None)
        if row is None:
            result.misses.append(f"Scenarios {number} {name}: missing row")
            continue
        for column, value in values.items():
            where = f"Scenarios {number} {column}"
            if column in places:
                result.number(where, column, row[places[column]], value)
            else:
                result.misses.append(f"{where}: missing column")


def is_number(cell):
    return isinstance(cell, int | float) and not isinstance(cell, bool)


def axis(header, start):
    found = [adder for words, adder in AXES.items() if words in header.lower()]
    return found[0] if header.startswith(start) and len(found) == 1 else None


def compare_grids(result, rows, inp):
    """Find each grid by its printed headers: "Across: ..." with its levels to the right, and "Down: ..." just below
    it with its levels underneath. Each level is turned back into an adder, and the model is run again."""
    base = recompute.base_levels(inp)
    seen = []
    for top, (row, below) in enumerate(pairwise(rows)):
        for place, cell in enumerate(row):
            across, down = axis(text(cell), "Across:"), axis(text(below[place]), "Down:")
            if frozenset({across, down}) not in recompute.GRIDS:
                continue
            seen.append(frozenset({across, down}))
            columns = [n for n in range(place + 1, len(row)) if is_number(row[n])]
            levels = list(takewhile(lambda r, n=place: is_number(r[n]), rows[top + 2:]))
            if len(columns) < 2 or len(levels) < 2:
                result.misses.append(f"Sensitivity {text(cell)}: no levels")
            for line in levels:
                for n in columns:
                    adders = {across: row[n] - base[across], down: line[place] - base[down]}
                    name, value = recompute.grid(inp, **adders)
                    result.number(f"Sensitivity {name} at {across} {row[n]:g}, {down} {line[place]:g}", name, line[n],
                                  value)
    for wanted in recompute.GRIDS:
        if seen.count(wanted) != 1:
            result.misses.append(f"Sensitivity grid of {' and '.join(sorted(wanted))}: found {seen.count(wanted)} times")


def compare_tables(result, rows, inp):
    """Find each one-way table by its column headers. The rates are in column B, one row each."""
    for headers, table in TABLES.items():
        found = [n for n, row in enumerate(rows) if set(headers) <= set(map(text, row))]
        if len(found) != 1:
            result.misses.append(f"Sensitivity table of {headers[0]}: found {len(found)} times")
            continue
        header = [text(cell) for cell in rows[found[0]]]
        below = dropwhile(lambda r: not is_number(r[1]), rows[found[0] + 1:])
        lines = list(takewhile(lambda r: is_number(r[1]), below))
        expected = table(inp)
        if len(lines) != len(expected):
            result.misses.append(f"Sensitivity table of {headers[0]}: {len(lines)} rows, expected {len(expected)}")
        for line, (rate, values) in zip(lines, expected.items(), strict=False):
            result.number(f"Sensitivity rate {rate:.4f}", "cost_of_capital", line[1], rate)
            for title, (name, value) in zip(headers, values.items(), strict=True):
                result.number(f"Sensitivity {name} at a rate of {rate:.4f}", name, line[header.index(title)], value)


def compare_headed(result, name, rows, expected):
    """A sheet with several tables: a figure's column is the nearest header above it with that title."""
    ids = {}
    for number, row in enumerate(rows):
        ids.setdefault(text(row[0]), []).append(number)
    for column, values in expected.items():
        for row, value in values.items():
            where = f"{name} {row} {column}"
            found = ids.get(row, [])
            if len(found) != 1:
                result.misses.append(f"{where}: {'row id is used twice' if found else 'missing row'}")
                continue
            cells = rows[found[0]]
            if column == receipt.FIRST:
                picked = [cells[3]]
            elif column == receipt.LAST:
                picked = ([cell for cell in cells[3:] if text(cell)] or [None])[-1:]
            else:
                # The header may go on, as in "FY2023 (part year with Shaw)".
                place = next((n for above in reversed(rows[:found[0]]) for n, cell in enumerate(above)
                              if text(cell) == column or text(cell).startswith((f"{column} ", f"{column},"))), None)
                if place is None:
                    result.misses.append(f"{where}: missing column")
                    continue
                picked = [cells[place]]
            for cell in picked:
                if value is None or value == receipt.WORDS:
                    if bool(text(cell)) != (value == receipt.WORDS):
                        result.misses.append(f"{where}: found {cell!r}, expected {value or 'a blank'}")
                elif isinstance(value, str):
                    result.words(where, cell, value)
                else:
                    result.number(where, column if column == "difference_share" else row, cell, value)


def compare_results(result, rows, later):
    """Every figure listed in Results has to be in the CSV, under the same id and with the same value."""
    header = [text(cell).lower() for cell in rows[HEADER_ROW - 1]] if len(rows) >= HEADER_ROW else []
    if "value" not in header:
        result.misses.append("Results: no value column")
        return
    listed = {text(row[0]): row[header.index("value")] for row in rows[HEADER_ROW:] if text(row[0])}
    control = listed.pop("control_total", None)
    if not listed:
        result.misses.append("Results: no figures")
    known = [later.facts[key] for key in listed if key in later.facts]
    result.number("Results control_total", "control_total", control, sum(known))
    for key, value in listed.items():
        if key in later.facts:
            result.number(f"Results {key}", key, value, later.facts[key])
        else:
            result.misses.append(f"Results {key}: not in facts_later.csv")


def compare_final(result, sheets, inp, later):
    expected = receipt.receipt(inp, later)
    for name, columns in expected.items():
        if name in sheets:
            compare_headed(result, name, sheets[name], columns)
        else:
            result.misses.append(f"{name}: missing sheet")
    if "Results" in sheets:
        compare_results(result, sheets["Results"], later)
    else:
        result.misses.append("Results: missing sheet")


def compare(path=WORKBOOK, inp=None, later=None):
    inp = inp or recompute.Inputs()
    result = Comparison()
    book = openpyxl.load_workbook(path, data_only=True)
    sheets = {sheet.title: list(sheet.iter_rows(values_only=True)) for sheet in book.worksheets}
    for name, expected in recompute.model(inp).items():
        if name in sheets:
            compare_sheet(result, name, sheets[name], expected)
        else:
            result.misses.append(f"{name}: missing sheet")
    if "Scenarios" in sheets:
        compare_scenarios(result, sheets["Scenarios"], inp)
    else:
        result.misses.append("Scenarios: missing sheet")
    if "Sensitivity" in sheets:
        compare_grids(result, sheets["Sensitivity"], inp)
        compare_tables(result, sheets["Sensitivity"], inp)
    else:
        result.misses.append("Sensitivity: missing sheet")
    checks = [row for row in sheets.get("Checks", []) if text(row[0]) == "all_checks"]
    if len(checks) == 1:
        result.number("Checks all_checks", "all_checks", checks[0][4], 1)
    else:
        result.misses.append("Checks all_checks: missing row")
    if "final" in Path(path).parts or {"Results", "Peers", "Forecast", "Receipt"} & set(sheets):
        compare_final(result, sheets, inp, later or receipt.Later())
    return result


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else WORKBOOK
    if not path.exists():
        print(f"no workbook at {path}")
        return 1
    result = compare(path)
    print(f"{result.compared} cells compared, {len(result.misses)} misses")
    for tolerance, (difference, where) in result.largest.items():
        print(f"largest difference where the tolerance is {tolerance:f}: {difference:.9f} at {where}")
    print("\n".join(result.misses))
    return 1 if result.misses or not result.compared else 0


if __name__ == "__main__":
    sys.exit(main())
