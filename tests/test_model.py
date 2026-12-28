"""The committed workbook, read without Excel: its formulas, and the values Excel saved with them."""
import csv
import re

import openpyxl
import pytest
from openpyxl.formula import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.formula import DataTableFormula

from scripts.build_model import ASSETS, CLAIMS, OUTPUT, ROOT, build, fact_id

TOLERANCE = 0.001
ALLOWED = {0, 1, 100, 1000, 1000000}  # 0, 1 and unit conversions: cents, thousandths, millions
SHEETS = ["Cover", "Inputs", "Rogers", "Shaw", "DCF", "Comps", "Deal", "ProForma", "Accretion", "Returns", "Sensitivity",
          "Scenarios", "Checks"]


def load(data_only):
    return openpyxl.load_workbook(OUTPUT, data_only=data_only)


@pytest.fixture(scope="module")
def formulas():
    return load(False)


@pytest.fixture(scope="module")
def values():
    return load(True)


@pytest.fixture(scope="module")
def built():
    return build()


def cells(book):
    for sheet in book:
        for line in sheet.iter_rows():
            for cell in line:
                if cell.value is not None:
                    yield sheet.title, cell


def lines(sheet):
    return {line[0].value: line for line in sheet.iter_rows() if line[0].value}


def number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def rows_of(name):
    with open(ROOT / "data" / name, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


# Each finder returns what is wrong, so the tests at the bottom can run it on a workbook broken on purpose.

def error_values(values):
    return [f"{sheet}!{c.coordinate}" for sheet, c in cells(values) if isinstance(c.value, str) and c.value[0] == "#"]


def missing_values(formulas, values):
    """A formula with no saved value: the file didn't go through Excel."""
    return [f"{sheet}!{c.coordinate}" for sheet, c in cells(formulas)
            if c.data_type == "f" and values[sheet][c.coordinate].value is None]


def typed_numbers(formulas):
    results = set()  # Excel saves the results of a data table as plain values
    for sheet, cell in cells(formulas):
        if isinstance(cell.value, DataTableFormula):
            results |= {(sheet, c.coordinate) for line in formulas[sheet][cell.value.ref] for c in line}
    found = []
    for sheet, cell in cells(formulas):
        if isinstance(cell.value, str) and cell.value.startswith("="):
            found += [f"{sheet}!{cell.coordinate} {t.value}" for t in Tokenizer(cell.value.replace("CHAR(10)", "")).items  # a line break
                      if t.type == "OPERAND" and t.subtype == "NUMBER" and float(t.value) not in ALLOWED]
        elif number(cell.value) and cell.value not in (0, 1) and sheet not in ("Inputs", "Results") \
                and (sheet, cell.coordinate) not in results:
            found.append(f"{sheet}!{cell.coordinate} {cell.value}")
    return found


def balance_gaps(values):
    """Adds the lines up here, rather than trusting the workbook's own check rows."""
    checked, found = 0, []
    for sheet, prefix in (("Rogers", ""), ("Shaw", ""), ("ProForma", "closing_"), ("ProForma", "")):
        line = lines(values[sheet])
        for column in range(3, 12):
            assets, claims = ([line[prefix + i][column].value for i, _ in group] for group in (ASSETS, CLAIMS))
            if assets[0] is None:
                continue
            checked += 1
            own_check = line[f"{prefix}balance_check"][column].value
            if abs(sum(assets) - sum(claims)) > TOLERANCE or abs(own_check) > TOLERANCE:
                found.append((sheet, prefix, column, sum(assets) - sum(claims), own_check))
    assert checked == 9 + 9 + 4 + 7
    return found


def failed_checks(values):
    line = lines(values["Checks"])
    assert list(line)[-1] == "all_checks" and len(line) > 45
    return [i for i, cell in line.items() if cell[0].row > 4 and cell[4].value != 1]


def broken_rules(values):
    """The rules the balance checks can't see, worked out again from the figures around them."""
    rogers, shaw, merged = (lines(values[s]) for s in ("Rogers", "Shaw", "ProForma"))
    single = {s: {i: line[3].value for i, line in lines(values[s]).items()} for s in ("DCF", "Deal", "Comps", "Returns")}
    fact = {fact_id(f): float(f["value"]) for f in rows_of("facts_announcement.csv")}
    assumed = {a["id"]: float(a["value"]) for a in rows_of("assumptions.csv") if a["value"] and a["period"] == "all"}
    keep, at_2021, at_2027 = 1 - assumed["general.tax_rate"], 5, 11
    deal, d = single["Deal"], single["DCF"]

    def shaw_at(id, column):
        return shaw[id][column].value

    steady = (shaw_at("ebitda", at_2027) + shaw_at("depreciation", at_2027)) * keep \
        + shaw_at("change_working_capital", at_2027) - d["growth"] / (1 + d["growth"]) * shaw_at("fixed_assets", at_2027)
    years = range(at_2021 + 1, at_2027 + 1)
    wacc = d["wacc"]
    factor = {c: 1 / (1 + wacc) ** (c - at_2021 - 0.5) for c in years}
    value = by_multiple = sum(shaw_at("free_cash_flow", c) * factor[c] for c in years)
    by_multiple += d["terminal_multiple"] * shaw_at("ebitda", at_2027) / (1 + wacc) ** 6
    value += steady * (1 + d["growth"]) / (wacc - d["growth"]) / (1 + wacc) ** 5.5
    bought = sum(fact[f"Shaw.class_{c}_shares.FY2020"] - fact[f"Shaw.class_{c}_shares.2021-03-12"] for c in "ab") / 1e6
    paid = -bought * assumed["shaw.buyback_price"]
    equity = shaw_at("equity", 4) + sum(shaw_at(i, at_2021) for i in ("net_income", "dividends", "buybacks"))
    preferred = deal["preferred_redemption"]
    net_debt = {c: shaw_at("debt", c) + shaw_at("leases", c) - shaw_at("cash", c) + preferred for c in (4, at_2021)}
    price = deal["equity_price"] + deal["options_cost"]
    returns = single["Returns"]
    for_ever = factor[at_2027] / wacc
    saved = sum(merged["synergies"][c].value * keep * factor[c] for c in years) + merged["run_rate"][3].value * keep * for_ever
    spent = sum(merged["integration"][c].value * keep * factor[c] for c in years)
    per_dollar = sum(merged["phase_in"][c].value * keep * factor[c] for c in years) + keep * for_ever
    before_savings = {"": value - price - net_debt[at_2021] - deal["fees"] + spent}
    before_savings["_multiple"] = before_savings[""] - value + by_multiple
    promised = sum(fact[f"Deal.promise_{i}.2021-03-15"] for i in ("5g_investment", "rural_fund", "extra_investment"))
    pairs = {
        "terminal_fcf": (d["terminal_fcf"], steady),
        "ev_growth": (d["ev_growth"], value),
        "buybacks": (shaw_at("buybacks", at_2021), paid),
        "shaw_equity": (shaw_at("equity", at_2021), equity),
        "net_debt_at_announcement": (single["Comps"]["net_debt_at_announcement"], net_debt[4] - paid),
        "ev_paid": (deal["ev_paid"], price + net_debt[4] - paid),
        "ev_paid_closing": (deal["ev_paid_closing"], price + net_debt[at_2021]),
        "ev_multiple": (d["ev_multiple"], by_multiple),
        "value_savings": (returns["value_savings"], saved),
        "value_integration": (returns["value_integration"], spent),
        "value_synergies": (returns["value_synergies"], saved + spent),
        "extra_investment_cost": (returns["extra_investment_cost"], promised / 5 * sum(factor[c] for c in list(years)[:5])),
    }
    for method, rest in before_savings.items():
        pairs[f"net_value{method}"] = (returns[f"net_value{method}"], rest + saved)
        pairs[f"synergies_needed{method}"] = (returns[f"synergies_needed{method}"], -rest / per_dollar)
    for id in ("revenue", "ebitda", "capex", "depreciation"):
        gaps = [merged[id][c].value - (merged["synergies"][c].value if id == "ebitda" else 0)
                - rogers[id][c].value - shaw_at(id, c) for c in years]
        pairs[f"merged_{id}"] = (sum(map(abs, gaps)), 0)
    return [name for name, (shown, expected) in pairs.items() if abs(shown - expected) > TOLERANCE]


def formula_differences(formulas, built):
    def content(book):
        result = {}
        for sheet, c in cells(book):
            if isinstance(c.value, DataTableFormula):
                t = c.value
                flags = [str(x or 0).lower() in ("1", "true") for x in (t.dt2D, t.dtr)]
                result[sheet, c.coordinate] = (t.ref, t.r1, t.r2, *flags)
            elif c.data_type == "f":
                result[sheet, c.coordinate] = c.value.replace(" ", "")
        return result

    saved, now = content(formulas), content(built)
    assert len(now) > 1500
    return [key for key in saved.keys() | now.keys() if saved.get(key) != now.get(key)]


def input_differences(formulas, values):
    """Every CSV row is on Inputs with its value, and nothing else is typed in the value column."""
    on_sheet, typed = {}, 0
    for line in formulas["Inputs"].iter_rows(min_row=4):
        key = (line[0].value, line[4].value)
        if key[0] and not str(key[0]).startswith("scenario."):
            assert key not in on_sheet, key
            on_sheet[key] = (values["Inputs"][line[3].coordinate].value, line[2].value)
            typed += number(line[3].value)
    facts, assumptions = rows_of("facts_announcement.csv"), rows_of("assumptions.csv")
    by_id = {fact_id(f): float(f["value"]) for f in facts}

    def side(text):
        return sum(float(f"{sign or '+'}1") * by_id[i] for sign, i in re.findall(r"([+-]?)([A-Za-z]+\.\w+\.\w+)", text))

    expected = {(fact_id(f), f["period"]): (float(f["value"]), f["unit"]) for f in facts}
    for a in assumptions:
        worked_out = a["value"] or side(a["numerator"]) / (side(a["denominator"]) if a["denominator"] else 1)
        expected[a["id"], a["period"]] = (float(worked_out), a["unit"])
    found = [key for key, (value, unit) in expected.items()
             if key not in on_sheet or abs(on_sheet[key][0] - value) > 1e-12 or on_sheet[key][1] != unit]
    if typed != len(facts) + sum(1 for a in assumptions if a["value"]):
        found.append(("typed numbers", typed))
    return found


def uneven_rows(formulas):
    """Forecast formulas are the same across a row: the 2022E formula, moved along, gives the later years."""
    found = []
    for sheet in ("Rogers", "Shaw", "DCF", "ProForma", "Accretion", "Returns"):
        for line in formulas[sheet].iter_rows(min_row=5):
            first = line[6]
            if first.data_type != "f" or str(line[0].value).startswith("closing_"):
                continue
            for cell in line[7:12]:
                if cell.value != Translator(first.value, first.coordinate).translate_formula(cell.coordinate):
                    found.append(f"{sheet}!{cell.coordinate}")
    return found


def test_sheets_in_order(formulas):
    assert formulas.sheetnames == SHEETS


def test_no_errors_and_every_formula_has_a_value(formulas, values):
    assert error_values(values) == []
    assert missing_values(formulas, values) == []


def test_no_typed_numbers_outside_inputs(formulas):
    assert typed_numbers(formulas) == []


def test_every_balance_sheet_balances(values):
    assert balance_gaps(values) == []


def test_all_checks_pass(values):
    assert failed_checks(values) == []


def test_rules_the_balance_checks_cannot_see(values):
    assert broken_rules(values) == []


def test_every_scenario_balances(values):
    sheet, scenarios = values["Scenarios"], rows_of("scenarios.csv")
    header = [c.value for c in sheet[8]]
    table = {line[0].value: dict(zip(header, (c.value for c in line))) for line in sheet.iter_rows(min_row=10)
             if line[0].value}
    assert {number: line["name"] for number, line in table.items()} == {int(s["number"]): s["name"] for s in scenarios}
    assert all(abs(line["largest_balance_error"]) <= TOLERANCE for line in table.values())
    # The no-synergies scenario is the same deal as the no-synergies lines of the base case.
    for year, column in (("2022E", 6), ("2023E", 7), ("2024E", 8)):
        accretion = lines(values["Accretion"])
        gap = table[2][f"accretion_{year}"] - accretion["accretion_no_synergies"][column].value
        assert abs(gap * accretion["eps_alone"][column].value) <= TOLERANCE


def test_saved_at_rest(formulas):
    assert formulas["Scenarios"]["D4"].value == 1
    assert formulas.defined_names["scenario"].attr_text == "Scenarios!$D$4"
    adders = [line[3].value for i, line in lines(formulas["Sensitivity"]).items() if i.startswith("adder_")]
    assert adders == [0, 0, 0, 0]


def test_formulas_are_the_ones_the_script_writes(formulas, built):
    assert formula_differences(formulas, built) == []


def test_inputs_match_the_csv_files(formulas, values):
    assert input_differences(formulas, values) == []


def test_formulas_are_the_same_across_a_row(formulas):
    assert uneven_rows(formulas) == []


def test_a_number_pasted_over_a_formula_is_caught(built):
    broken = load(False)
    broken["Rogers"]["H17"] = 15503.1
    assert typed_numbers(broken) == ["Rogers!H17 15503.1"]
    assert formula_differences(broken, built) == [("Rogers", "H17")]
    assert uneven_rows(broken) == ["Rogers!H17"]


def test_a_number_typed_into_a_formula_is_caught(built):
    broken = load(False)
    broken["Deal"]["D21"] = broken["Deal"]["D21"].value + "*1.05"
    assert typed_numbers(broken) == ["Deal!D21 1.05"]
    assert formula_differences(broken, built) == [("Deal", "D21")]


def test_a_changed_input_is_caught():
    broken = load(True)
    lines(broken["Inputs"])["Shaw.goodwill.FY2020"][3].value += 1
    assert input_differences(load(False), broken) == [("Shaw.goodwill.FY2020", "FY2020")]


def test_a_balance_that_is_off_is_caught():
    broken = load(True)
    lines(broken["ProForma"])["goodwill"][8].value += 1
    assert [gap[:3] for gap in balance_gaps(broken)] == [("ProForma", "", 8)]


def test_growth_that_nobody_pays_for_is_caught():
    broken = load(True)
    dcf = lines(broken["DCF"])
    dcf["terminal_fcf"][3].value -= dcf["growth_spending"][3].value
    assert broken_rules(broken) == ["terminal_fcf"]


def test_a_break_even_that_shrinks_the_integration_bill_is_caught():
    broken = load(True)
    returns = {i: line[3] for i, line in lines(broken["Returns"]).items()}
    run_rate = lines(broken["ProForma"])["run_rate"][3].value
    returns["synergies_needed"].value = run_rate * (1 - returns["net_value"].value / returns["value_synergies"].value)
    assert broken_rules(broken) == ["synergies_needed"]


def test_missing_buybacks_are_caught():
    broken = load(True)
    lines(broken["Shaw"])["buybacks"][5].value = 0
    assert broken_rules(broken) == ["buybacks", "shaw_equity"]


def test_a_merged_line_that_is_off_is_caught():
    broken = load(True)
    lines(broken["ProForma"])["revenue"][8].value += 1
    assert broken_rules(broken) == ["merged_revenue"]
