"""The final workbook. The first part reads saved values and runs anywhere. The last part changes inputs in real Excel."""
import faulthandler
import io
import re
import subprocess
import sys

import openpyxl
import pytest
from openpyxl.worksheet.formula import DataTableFormula

from scripts.verify_facts import ROOT

sys.path.insert(0, str(ROOT / "scripts"))
from build_receipt import NEW_SHEETS, OUTPUT, build
from test_model import SHEETS, cells, error_values, formula_differences, lines, missing_values, rows_of, typed_numbers

MACRO = OUTPUT.with_suffix(".xlsm")
FROZEN = "announcement-day:model/announcement/deal_receipt_2021.xlsx"
CLOSE = 1e-6
MET, NOT_MET, CLAIMED = "met", "not met", "company says met, filings can't confirm"
MET_OWN, WOULD, WOULD_NOT = "met, on Rogers' own measure only", "would be met (added later)", "would not be met (added later)"
VISIBLE, PARTLY, HIDDEN = "visible in the accounts", "partly visible", "not visible"


def load(data_only, path=OUTPUT):
    return openpyxl.load_workbook(path, data_only=data_only)


@pytest.fixture(scope="module")
def formulas():
    return load(False)


@pytest.fixture(scope="module")
def values():
    return load(True)


@pytest.fixture(scope="module")
def frozen():
    data = subprocess.run(["git", "show", FROZEN], cwd=ROOT, check=True, capture_output=True).stdout
    return {data_only: load(data_only, io.BytesIO(data)) for data_only in (False, True)}


# ---- the 13 announcement-day sheets

def frozen_differences(book, frozen):
    """Every cell of the announcement-day sheets: its formula, or what is typed or saved in it."""
    def content(source):
        found = {}
        for sheet, cell in cells(source):
            value = cell.value
            if sheet in SHEETS:
                is_table = isinstance(value, DataTableFormula)
                found[sheet, cell.coordinate] = (value.ref, value.r1, value.r2) if is_table else value
        return found

    def same(a, b):
        if isinstance(a, float) or isinstance(b, float):
            return a is not None and b is not None and abs(a - b) <= 1e-9 * max(1, abs(a))
        return a == b

    now, then = content(book), content(frozen)
    assert len(then) > 5000
    return sorted(key for key in now.keys() | then.keys() if not same(now.get(key), then.get(key)))


@pytest.mark.parametrize("path", [OUTPUT, MACRO], ids=["xlsx", "xlsm"])
@pytest.mark.parametrize("data_only", [False, True], ids=["formulas and inputs", "saved values"])
def test_the_frozen_sheets_equal_the_tagged_file(path, data_only, frozen):
    assert frozen_differences(load(data_only, path), frozen[data_only]) == []


def test_a_change_to_a_frozen_sheet_is_caught(frozen):
    book = load(False)
    lines(book["Inputs"])["Shaw.goodwill.FY2020"][3].value += 1
    book["Deal"]["D21"].value += "+0"
    changed = lines(book["Inputs"])["Shaw.goodwill.FY2020"][3].coordinate
    assert frozen_differences(book, frozen[False]) == [("Deal", "D21"), ("Inputs", changed)]


# ---- the four new sheets

def test_sheet_order(formulas):
    assert formulas.sheetnames == NEW_SHEETS + SHEETS
    assert load(False, MACRO).sheetnames == [*NEW_SHEETS, *SHEETS, "Summary"]
    assert formulas.active.title == "Receipt"
    # Row 4 holds the column ids for the scripts that read this sheet. Row 3 says the same for people.
    receipt = formulas["Receipt"]
    assert receipt.row_dimensions[4].hidden and receipt["F4"].value == "figure_2024" and receipt["F3"].value == "2024 figure"
    assert [bool(c.value) for c in receipt[3]][3:] == [bool(c.value) for c in receipt[4]][3:]


def test_no_errors_no_empty_formulas_no_typed_numbers(formulas, values):
    assert error_values(values) == []
    assert missing_values(formulas, values) == []
    assert typed_numbers(formulas) == []


def test_formulas_are_the_ones_the_script_writes(formulas):
    built = build()
    assert formula_differences(formulas, built) == []
    macro = load(False, MACRO)
    del macro["Summary"]
    assert formula_differences(macro, built) == []


def results_differences(formulas):
    csv = {f"{f['entity']}.{f['line']}.{f['period']}.{f['doc_id']}": f for f in rows_of("facts_later.csv")}
    links = {s["doc_id"]: s["url"] for s in rows_of("sources.csv")}
    on_sheet = {i: line for i, line in lines(formulas["Results"]).items() if line[0].row > 4 and "." in i}
    assert len(on_sheet) > 100
    return [i for i, line in on_sheet.items()
            if i not in csv or line[3].value != float(csv[i]["value"]) or line[2].value != csv[i]["unit"]
            or line[5].value != int(csv[i]["pdf_page"]) or not line[7].hyperlink.target.startswith(links[csv[i]["doc_id"]])]


def test_results_match_the_csv(formulas):
    assert results_differences(formulas) == []
    figures = [line[3].value for i, line in lines(formulas["Results"]).items() if line[0].row > 4 and "." in i]
    assert lines(formulas["Results"])["control_total"][3].value == pytest.approx(sum(figures), abs=CLOSE)


def test_a_changed_result_is_caught():
    broken = load(False)
    lines(broken["Results"])["Rogers.revenue.FY2024.RCI_AR24"][3].value += 1
    assert results_differences(broken) == ["Rogers.revenue.FY2024.RCI_AR24"]


def headed(sheet, header_row):
    return {c.value: c.column - 1 for c in sheet[header_row] if c.value}


def table(sheet, header_row):
    """{(row id, column header): value} under one header row."""
    names = headed(sheet, header_row)
    return {(i, name): line[at].value for i, line in lines(sheet).items() if line[0].row > header_row
            for name, at in names.items()}


def worked_out():
    """The figures on Receipt, from the CSV files alone."""
    later = {(f["entity"], f["line"], f["period"], f["doc_id"]): float(f["value"]) for f in rows_of("facts_later.csv")}
    fact = {(f["entity"], f["line"], f["period"]): float(f["value"]) for f in rows_of("facts_announcement.csv")}
    keep = 1 - next(float(a["value"]) for a in rows_of("assumptions.csv") if a["id"] == "general.tax_rate")

    def rogers(line, year):
        return later["Rogers", line, f"FY{year}", f"RCI_AR{max(year, 2023) - 2000}"]

    def shaw(line):
        return later["Shaw", line, "FY2022", "SHAW_AR22"]

    def bought(line):
        return later["Shaw", line, "2023-04-03", "RCI_AR23"]

    def peer(name, line, year, report):
        doc = {"BCE": "BCE", "TELUS": "T"}[name]
        return later[name, line, f"FY{year}", f"{doc}_AR{report}"]

    out = {}
    revenue_2022 = rogers("revenue", 2022) + shaw("revenue_wireline")
    ebitda_2022 = rogers("adjusted_ebitda", 2022) + shaw("adjusted_ebitda_wireline")
    cable_revenue = rogers("revenue_cable", 2022) + shaw("revenue_wireline")
    cable_ebitda = rogers("adjusted_ebitda_cable", 2022) + shaw("adjusted_ebitda_wireline")
    costs_2022 = -rogers("operating_costs", 2022) + shaw("revenue_wireline") - shaw("adjusted_ebitda_wireline")
    cable_costs = -rogers("operating_costs_cable", 2022) + shaw("revenue_wireline") - shaw("adjusted_ebitda_wireline")
    owed = sum(bought(i) for i in ("short_term_borrowings", "long_term_debt_current", "long_term_debt",
                                   "lease_liabilities_current", "lease_liabilities"))
    deal_costs = -later["Rogers", "shaw_costs", "FY2021", "RCI_AR22"] - sum(rogers("shaw_costs", y) for y in (2022, 2023, 2024))
    price = bought("net_cash_paid") + bought("share_consideration") - owed + deal_costs
    low, high = (fact["CIBC", f"wacc_{end}", "2021-03-12"] for end in ("low", "high"))
    wireline = shaw("revenue_wireline") / (shaw("revenue_wireline") + shaw("revenue_wireless"))
    old = -shaw("depreciation_amortization") * wireline
    uplift = -rogers("shaw_fair_value_depreciation", 2024)
    new = -bought("depreciation_since_closing_2023") * 12 / 9
    outage = rogers("outage_credits", 2022)
    grew = {}
    for name in ("BCE", "TELUS"):
        def margin(year, report, name=name):
            return peer(name, "adjusted_ebitda", year, report) / peer(name, "revenue", year, report)

        def cost(year, report, name=name):
            return peer(name, "revenue", year, report) - peer(name, "adjusted_ebitda", year, report)

        grew[name] = {
            "cost_growth": cost(2023, 23) / cost(2022, 23) * cost(2024, 24) / cost(2023, 24) - 1,
            "ebitda_growth": peer(name, "adjusted_ebitda", 2023, 23) / peer(name, "adjusted_ebitda", 2022, 23)
            * peer(name, "adjusted_ebitda", 2024, 24) / peer(name, "adjusted_ebitda", 2023, 24) - 1,
            "margin_change": margin(2023, 23) - margin(2022, 23) + margin(2024, 24) - margin(2023, 24)}
    grew["Average"] = {i: (grew["BCE"][i] + grew["TELUS"][i]) / 2 for i in grew["BCE"]}
    grew["No peers"] = {"cost_growth": 0}
    now, ebitda_now = rogers("revenue", 2024), rogers("adjusted_ebitda", 2024)
    for name, by in grew.items():
        out["combined_costs_2022", name] = costs_2022
        out["cost_test", name] = costs_2022 * (1 + by["cost_growth"]) + rogers("operating_costs", 2024)
        out["cable_cost_test", name] = cable_costs * (1 + by["cost_growth"]) + rogers("operating_costs_cable", 2024)
        if name == "No peers":
            continue
        change = by["margin_change"]
        out["margin_test", name] = (ebitda_now / now - ebitda_2022 / revenue_2022 - change) * now
        out["margin_test_outage", name] = (
            ebitda_now / now - (ebitda_2022 + outage) / (revenue_2022 + outage) - change) * now
        out["cable_margin_test", name] = (rogers("adjusted_ebitda_cable", 2024) / rogers("revenue_cable", 2024)
                                          - cable_ebitda / cable_revenue - change) * rogers("revenue_cable", 2024)
        alone = rogers("adjusted_ebitda", 2022) * (1 + by["ebitda_growth"])
        out |= {("rogers_alone_ebitda", name): alone, ("extra_ebitda", name): ebitda_now - alone,
                ("shaw_depreciation", name): old, ("price", name): price,
                ("extra_profit", name): (ebitda_now - alone - old) * keep,
                ("deal_return", name): (ebitda_now - alone - old) * keep / price,
                ("deal_return_full_depreciation", name): (ebitda_now - alone - old - uplift) * keep / price,
                ("deal_return_outage", name): (
                    ebitda_now - (rogers("adjusted_ebitda", 2022) + outage) * (1 + by["ebitda_growth"]) - old) * keep / price,
                ("deal_return_consent_fees", name): (ebitda_now - alone - old) * keep / (price - rogers("consent_fees", 2023)),
                ("deal_return_new_depreciation", name): (ebitda_now - alone - new) * keep / price}
        media = later["Rogers", "adjusted_ebitda_media", "FY2025", "RCI_AR25"] \
            - later["Rogers", "adjusted_ebitda_media", "FY2024", "RCI_AR25"]
        out["deal_return_2025", name] = (rogers("adjusted_ebitda", 2025) - media - alone - old) * keep \
            / (price - rogers("shaw_costs", 2025))
        for row, judged in (("return_against_capital", "deal_return"),
                            ("full_return_against_capital", "deal_return_full_depreciation")):
            made = out[judged, name]
            out[row, name] = "below" if made < low else "above" if made > high else "inside the range"
        tests = out["cost_test", name], out["margin_test", name]
        target = fact["Deal", "promise_synergies", "2021-03-15"]
        out["saving_verdict", name] = VISIBLE if min(tests) >= target else PARTLY if min(tests) > 0 else HIDDEN
    # The price's parts and the figures to compare with stand in the first column.
    out |= {("net_cash_paid", "BCE"): bought("net_cash_paid"), ("share_consideration", "BCE"): bought("share_consideration"),
            ("shaw_borrowings", "BCE"): -bought("short_term_borrowings") - bought("long_term_debt_current")
            - bought("long_term_debt"),
            ("shaw_leases", "BCE"): -bought("lease_liabilities_current") - bought("lease_liabilities"),
            ("shaw_costs", "BCE"): deal_costs, ("price_paid", "BCE"): price,
            ("cost_of_capital_low", "BCE"): low,
            ("cost_of_capital_high", "BCE"): high,
            ("borrowing_rate_2024", "BCE"): rogers("average_borrowing_rate", 2024)}
    eps_after = rogers("adjusted_eps_basic", 2024) - uplift * keep / rogers("weighted_shares_basic", 2024)
    promises = {
        ("eps_adjusted_with_depreciation", "figure_2024"): eps_after,
        ("eps_adjusted_with_depreciation", "got"): eps_after / rogers("adjusted_eps_basic", 2022) - 1,
        ("eps_adjusted_with_depreciation", "promised"): "significant rise",
        ("eps_reported", "figure_2024"): rogers("eps_basic", 2024),
        ("eps_adjusted", "figure_2024"): rogers("adjusted_eps_basic", 2024),
        ("cash_flow_per_share", "figure_2024"): rogers("operating_cash_flow", 2024) / rogers("weighted_shares_basic", 2024),
        ("synergies", "got"): later["Rogers", "synergies_reported", "2024-03-31", "RCI_Q124"],
        ("eps_reported", "got"): rogers("eps_basic", 2024) / rogers("eps_basic", 2022) - 1,
        ("eps_adjusted", "got"): rogers("adjusted_eps_basic", 2024) / rogers("adjusted_eps_basic", 2022) - 1,
        ("cash_flow_per_share", "got"): rogers("operating_cash_flow", 2024) / rogers("weighted_shares_basic", 2024)
        / rogers("operating_cash_flow", 2022) * rogers("weighted_shares_basic", 2022) - 1,
        ("leverage", "got"): later["Rogers", "pro_forma_leverage_ratio", "2023-06-30", "RCI_Q223"],
        ("rating", "got"): rogers("investment_grade_agencies", 2024)}
    return out, promises


VERDICTS = {"synergies": CLAIMED, "eps_reported": NOT_MET, "eps_adjusted": MET_OWN,
            "eps_adjusted_with_depreciation": WOULD_NOT, "cash_flow_per_share": MET, "leverage": MET,
            "payout": NOT_MET, "rating": MET, "closing": NOT_MET}


def differences(shown, expected):
    def same(a, b):
        return a == b if isinstance(b, str) else isinstance(a, (int, float)) and abs(a - b) <= CLOSE * max(1, abs(b))

    return [key for key, value in expected.items() if not same(shown.get(key), value)]


def receipt_differences(values):
    sheet = values["Receipt"]
    figures, promises = worked_out()
    peers = next(c.row for c in sheet["D"] if c.value == "BCE")
    promises |= {(i, "verdict"): word for i, word in VERDICTS.items()}
    alone = lines(values["Accretion"])["eps_alone"][8].value
    promises |= {(i, "rogers_alone"): alone for i in ("eps_reported", "eps_adjusted", "eps_adjusted_with_depreciation")}
    promises["cash_flow_per_share", "rogers_alone"] = lines(values["Accretion"])["cash_flow_alone"][8].value
    return differences(table(sheet, 4), promises) + differences(table(sheet, peers), figures)


def test_receipt_figures_and_verdicts_worked_out_again(values):
    assert receipt_differences(values) == []


@pytest.mark.parametrize(("id", "column"), [("cost_test", 3), ("deal_return", 5), ("deal_return_new_depreciation", 4),
                                            ("shaw_leases", 3), ("eps_reported", 7), ("eps_adjusted", 6),
                                            ("deal_return_full_depreciation", 5), ("eps_adjusted_with_depreciation", 5),
                                            ("deal_return_outage", 5), ("deal_return_consent_fees", 3),
                                            ("full_return_against_capital", 5), ("cash_flow_per_share", 6)])
def test_a_wrong_figure_on_the_receipt_is_caught(id, column):
    broken = load(True)
    cell = lines(broken["Receipt"])[id][column]
    cell.value = CLAIMED if isinstance(cell.value, str) else cell.value * 1.01
    assert [key[0] for key in receipt_differences(broken)] == [id]


def forecast_differences(values):
    """Wireless comes out of the forecast; everything else is the frozen figure for 2024E."""
    at = 8
    shaw, merged = lines(values["Shaw"]), lines(values["ProForma"])

    def f(id):
        return merged[id][at].value

    wireless = shaw["revenue_wireless"][at].value
    revenue, ebitda = f("revenue") - wireless, f("ebitda") - shaw["ebitda_wireless"][at].value
    borrowed = sum(f(f"interest_debt_{i}") for i in ("rogers", "shaw", "deal"))
    free_cash = f("ebitda") + f("capex") - borrowed + f("tax") + f("deferred_tax_unwind")
    expected = {
        ("revenue", "without_wireless"): revenue, ("ebitda", "without_wireless"): ebitda,
        ("operating_costs", "without_wireless"): revenue - ebitda, ("margin", "without_wireless"): ebitda / revenue,
        ("capex", "without_wireless"): -f("capex") - shaw["capex_share"][3].value * wireless,
        ("depreciation", "without_wireless"):
            -f("depreciation") - f("uplift_amortization") - shaw["depreciation_share"][3].value * wireless,
        ("payout_free_cash_flow", "forecast"): -f("dividends") / free_cash,
        ("eps", "forecast"): f("eps"), ("net_income", "forecast"): f("net_income"), ("leverage", "forecast"): f("leverage")}
    shown = table(values["Forecast"], 4)
    ids = [i for i, line in lines(values["Forecast"]).items() if 4 < line[0].row <= lines(values["Forecast"])["goodwill"][0].row]
    for id in ids:
        base = shown[id, "without_wireless"] if shown[id, "without_wireless"] is not None else shown[id, "forecast"]
        expected[id, "difference"] = shown[id, "actual"] - base
        expected[id, "difference_share"] = shown[id, "actual"] / base - 1
    return differences(shown, expected)


def test_forecast_worked_out_again(values):
    assert forecast_differences(values) == []
    broken = load(True)
    lines(broken["Forecast"])["capex"][4].value += 1
    assert ("capex", "without_wireless") in forecast_differences(broken)


def test_receipt_checks_pass_and_the_answer_leads(values):
    receipt = lines(values["Receipt"])
    checks = {i: line[5].value for i, line in receipt.items() if i.startswith(("check_", "receipt_checks"))}
    assert list(checks)[-1] == "receipt_checks" and len(checks) > 10 and set(checks.values()) == {1}
    answer, spread = values["Receipt"]["B2"].value.split("\n")
    assert answer == (
        "Rogers promised more than $1 billion a year of savings and reported $1 billion, but no filing lets us check it. Compared with two "
        "rivals, our tests on its 2024 accounts show between $0.1 and $1.2 billion, depending on the rival and the test. The deal earned about "
        "5.2% on its price in 2024, near the low end of the 5% to 6% that Shaw's bank CIBC estimated investors wanted in 2021. "
        "After all the depreciation on what it bought, it earned about 2.4%, well below that range.")
    assert spread.startswith("The averages are $0.7 billion on costs and $0.5 billion on margin. Against BCE alone")
    order = list(receipt)
    first = order.index("deal_return")
    assert order[first:first + 6] == ["deal_return", "deal_return_full_depreciation", "deal_return_outage",
                                      "deal_return_consent_fees", "return_against_capital", "full_return_against_capital"]
    assert order.index("eps_adjusted_with_depreciation") == order.index("eps_adjusted") + 1
    assert order.index("deal_return_new_depreciation") > order.index("cable_cost_test")
    assert f"{receipt['deal_return_full_depreciation'][5].value:.1%}" in answer
    for column, text in ((3, spread), (4, spread), (5, answer)):
        assert f"{receipt['deal_return'][column].value:.1%}" in text
    assert "Not investment advice. Not connected to Rogers or Shaw." in values["Receipt"]["F1"].value


# ---- real Excel: change an input, read the verdict, put the input back

class Live:
    def __init__(self, book):
        self.book = book
        sheets = load(False)
        self.rows = {name: {i: line[0].row for i, line in lines(sheets[name]).items()} for name in (*NEW_SHEETS, *SHEETS)}
        self.rows["Receipt"]["answer"] = 2

    def cell(self, sheet, id, column):
        return self.book.Worksheets(sheet).Range(f"{column}{self.rows[sheet][id]}")

    def address(self, match):
        sheet, id, column = match[1], *(match[2].rsplit("@", 1) if "@" in match[2] else (match[2], "D"))
        return f"{sheet}!${column}${self.rows[sheet][id]}"

    def after(self, changes, *wanted, read="Value"):
        """The wanted cells, as (sheet, id, column), while the changed cells hold other values."""
        before = [(self.cell(*where), self.cell(*where).Formula) for where, _ in changes]
        try:
            for where, value in changes:
                if isinstance(value, str):  # "=-{Results:some.id}" points a formula at another cell
                    value = re.sub(r"\{(\w+):([^}]+)\}", self.address, value)
                self.cell(*where).Value = value
            self.book.Application.Calculate()
            return [getattr(self.cell(*where), read) for where in wanted]
        finally:
            for cell, formula in before:
                cell.Formula = formula
            self.book.Application.Calculate()


@pytest.fixture(scope="module")
def live():
    winreg = pytest.importorskip("winreg", reason="needs Windows with Excel")
    try:
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application").Close()
    except OSError:
        pytest.skip("needs Excel")
    from excel import open_workbook
    with open_workbook(OUTPUT) as book:
        book.Application.Calculation = 2  # automatic except data tables, which none of this reads
        excel = Live(book)
        del book
        yield excel
        excel.book = None
        faulthandler.disable()  # Windows raises, and handles, an error as our Excel goes away. pytest would print it as a crash
    faulthandler.enable()


def shown(live, changes, sheet, id, column):
    """What a person sees in one cell while other cells hold other values."""
    return live.after(changes, (sheet, id, column), read="Text")[0]


def result(line, year, doc=None, entity="Rogers"):
    return "Results", f"{entity}.{line}.FY{year}.{doc or f'RCI_AR{max(year, 2023) - 2000}'}", "D"


SAID = "Results", "Rogers.synergies_reported.2024-03-31.RCI_Q124", "D"
LEVERAGE = "Results", "Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223", "D"
CLOSED = "Results", "Deal.closing_date.2023-04-03.RCI_AR23", "D"
EPS, ADJUSTED = "eps_basic", "adjusted_eps_basic"
UPLIFT = result("shaw_fair_value_depreciation", 2024)
COSTS, EBITDA = result("operating_costs", 2024), result("adjusted_ebitda", 2024)


@pytest.mark.parametrize(("row", "changes", "verdict"), [
    ("synergies", [(SAID, 999)], NOT_MET),
    ("synergies", [(SAID, 1500)], CLAIMED),
    ("eps_reported", [(result(EPS, 2024), 3.34)], NOT_MET),  # above 2022, below rogers_alone
    ("eps_reported", [(result(EPS, 2024), 4.68)], MET),
    ("eps_reported", [(result(EPS, 2024), 4.68), (result(EPS, 2022), 4.69)], NOT_MET),  # above rogers_alone, below 2022
    ("eps_adjusted", [(result(ADJUSTED, 2024), 4.60)], NOT_MET),
    ("eps_adjusted", [(result(ADJUSTED, 2022), 5.10)], NOT_MET),
    ("eps_adjusted_with_depreciation", [(result(ADJUSTED, 2024), 6.00)], WOULD),
    ("eps_adjusted_with_depreciation", [(result(ADJUSTED, 2024), 6.00), (result(ADJUSTED, 2022), 4.80)], WOULD_NOT),
    ("cash_flow_per_share", [(result("operating_cash_flow", 2024), 5000)], NOT_MET),  # above 2022, below our forecast
    ("cash_flow_per_share", [(result("operating_cash_flow", 2024), 4700)], NOT_MET),
    ("leverage", [(LEVERAGE, 5.4)], MET),
    ("leverage", [(LEVERAGE, 5.5)], NOT_MET),
    ("payout", [(result("payout_free_cash_flow", 2024), 0.29)], NOT_MET),
    ("payout", [(result("payout_net_income", 2024), 0.29)], NOT_MET),
    ("payout", [(result("payout_free_cash_flow", 2024), 0.29), (result("payout_net_income", 2024), 0.29)], MET),
    ("rating", [(result("investment_grade_agencies", 2024), 3)], NOT_MET),
    ("closing", [(CLOSED, 2022.49)], MET),
    ("closing", [(CLOSED, 2022.51)], NOT_MET),
])
def test_promise_verdicts_flip(live, row, changes, verdict):
    assert live.after(changes, ("Receipt", row, "H")) == [verdict]
    assert live.after([], ("Receipt", row, "H")) == [VERDICTS[row]]


def test_the_extra_depreciation_moves_only_the_added_rows(live):
    """With none of it, both added rows fall back to the figures above them, and only the word "only" leaves the verdicts."""
    pairs = [("eps_adjusted_with_depreciation", "eps_adjusted", "F"), ("deal_return_full_depreciation", "deal_return", "F")]
    wanted = [("Receipt", row, column) for *rows, column in pairs for row in rows]
    verdicts = [("Receipt", row, "H") for row in VERDICTS if row != "eps_adjusted_with_depreciation"]
    shown = live.after([(UPLIFT, 0)], *wanted, *verdicts)
    assert abs(shown[0] - shown[1]) < CLOSE and abs(shown[2] - shown[3]) < CLOSE
    assert shown[4:] == ["met, on Rogers' own measure" if row == "eps_adjusted" else word
                         for row, word in VERDICTS.items() if row != "eps_adjusted_with_depreciation"]


def test_the_notes_follow_the_figures(live):
    interest, payout = live.after([], ("Receipt", "eps_adjusted_with_depreciation", "I"), ("Receipt", "payout", "I"))
    assert interest.endswith(
        "Money borrowed early for Shaw cost about $0.31 a share in 2022, after tax and after the interest it earned")
    assert payout.endswith("so met needs both below 30%. The printed ratios count dividends paid in shares. "
                           "Cash dividends alone were 24% of free cash flow")
    earned_more = [(("Results", "Rogers.restricted_cash_interest.FY2022.RCI_AR22", "D"), 500)]
    assert "Money borrowed" not in live.after(earned_more, ("Receipt", "eps_adjusted_with_depreciation", "I"))[0]
    where = ("Receipt", "synergies", "I"), ("Receipt", "cost_test", "I")
    exact, nothing = live.after([], *where)
    assert "more than $1 billion; Rogers reported exactly that" in exact and nothing.endswith("gives 82, almost nothing")
    more, some = live.after([(SAID, 1100), (result("operating_costs", 2024), -10700)], *where)
    assert "exactly" not in more and "almost nothing" not in some


RETURN_AT = ("Receipt", "deal_return", "F"), ("Receipt", "return_against_capital", "F")


def ebitda_for(live, wanted):
    """The 2024 adjusted EBITDA that gives this average return: it moves in a straight line."""
    base, low = live.cell(*EBITDA).Value, 9000
    at_low = live.after([(EBITDA, low)], RETURN_AT[0])[0]
    slope = (live.cell(*RETURN_AT[0]).Value - at_low) / (base - low)
    return low + (wanted - at_low) / slope


@pytest.mark.parametrize(("wanted", "text", "word", "cell"), [
    (0.0494, "4.9%", "below", "4.9%"), (0.04962, "4.96%", "below", "4.962%"), (0.04999, "4.99%", "below", "4.999%"),
    (0.0504, "5.0%", "inside the range", "5.0%"), (0.0597, "6.0%", "inside the range", "6.0%"),
    (0.06018, "6.02%", "above", "6.018%"), (0.0606, "6.1%", "above", "6.1%"),
])
def test_a_return_near_an_edge_is_not_rounded_over_it(live, wanted, text, word, cell):
    changes = [(EBITDA, ebitda_for(live, wanted))]
    answer, verdict, note = live.after(changes, ("Receipt", "answer", "B"), RETURN_AT[1], ("Receipt", "return_against_capital", "I"))
    assert verdict == word and shown(live, changes, *RETURN_AT[0]) == cell
    assert f"earned about {text} on its price" in answer and f"{text} becomes" in note
    assert ("just below" in answer, "just above" in answer) == (word == "below", word == "above")


def costs_for(wanted):
    """2024 operating costs that give BCE's cost test this value."""
    return lambda live: -(live.cell("Receipt", "expected_costs", "D").Value - wanted)


@pytest.mark.parametrize(("bce", "note", "sentence", "low_end", "cell"), [
    (-318, "gives -318", "shows -$318 million", "between nothing and", "(318)"),
    (0.3, "gives 0.30, almost nothing", "shows $0.30 million", "between $0.01 and", "0.30"),
    (40, "gives 40, almost nothing", "shows $40 million", "between $0.04 and", "40"),
    (400, "gives 400", "shows $400 million", "between $0.4 and", "400"),
    (999.7, "gives 999.70", "shows $999.70 million", "between $0.5 and", "999.70"),
])
def test_amounts_are_written_properly(live, bce, note, sentence, low_end, cell):
    changes = [(COSTS, costs_for(bce)(live))]
    beside, answer = live.after(changes, ("Receipt", "cost_test", "I"), ("Receipt", "answer", "B"))
    assert beside.endswith(note) and sentence in answer and low_end in answer
    assert "$-" not in answer
    assert shown(live, changes, "Receipt", "cost_test", "D").strip() == cell


def test_an_average_just_below_the_promise_does_not_read_as_the_promise(live):
    average = live.cell("Receipt", "expected_costs", "F").Value
    answer = live.after([(COSTS, -(average - 972))], ("Receipt", "answer", "B"))[0]
    assert "The averages are $0.97 billion on costs" in answer
    answer = live.after([(COSTS, -(average + 30))], ("Receipt", "answer", "B"))[0]
    assert "The averages are -$0.03 billion on costs" in answer


@pytest.mark.parametrize("claim", [960, 999])
def test_a_claim_just_below_the_promise_does_not_read_as_the_promise(live, claim):
    answer, word = live.after([(SAID, claim)], ("Receipt", "answer", "B"), ("Receipt", "synergies", "H"))
    assert f"Rogers reported ${claim / 1000} billion a year of savings, less than it promised." in answer and word == NOT_MET


def test_only_goes_when_the_row_below_passes_too(live):
    where = ("Receipt", "eps_adjusted", "H"), ("Receipt", "eps_adjusted_with_depreciation", "H")
    assert live.after([(UPLIFT, -100)], *where) == ["met, on Rogers' own measure", WOULD]
    assert live.after([], *where) == [MET_OWN, WOULD_NOT]
    assert live.after([(result(ADJUSTED, 2024), 4.60)], *where) == [NOT_MET, WOULD_NOT]


def test_earnings_that_look_equal_get_more_decimals(live):
    changes = [(result(EPS, 2024), 4.67)]  # our forecast without Shaw is 4.6673
    assert live.after(changes, ("Receipt", "eps_reported", "H")) == [MET]
    assert [shown(live, changes, "Receipt", "eps_reported", c) for c in "FG"] == ["$4.6700", "$4.6673"]
    assert [shown(live, [], "Receipt", "eps_reported", c) for c in "FG"] == ["$3.25", "$4.67"]




@pytest.mark.parametrize(("changes", "verdict", "words"), [
    ([(COSTS, -10600), (EBITDA, 10150)], VISIBLE, "show between $0.5 and $1.6 billion"),
    ([(COSTS, -10600)], PARTLY, "show between $0.5 and $1.6 billion"),  # the cost test alone reaches the promise
    ([(COSTS, -11700)], HIDDEN, "show between nothing and $0.5 billion"),
    ([(COSTS, -13000), (EBITDA, 8000)], HIDDEN, "show no saving on either test"),
])
def test_the_saving_verdict_flips(live, changes, verdict, words):
    shown, answer = live.after(changes, ("Receipt", "saving_verdict", "F"), ("Receipt", "answer", "B"))
    assert shown == verdict and words in answer


def test_a_smaller_claim_changes_the_first_sentence(live):
    answer = live.after([(SAID, 600)], ("Receipt", "answer", "B"))[0]
    assert "Rogers reported $0.6 billion a year of savings, less than it promised." in answer


@pytest.mark.parametrize(("ebitda", "place", "first", "second"), [
    (9047, "below", "well below the 5% to 6%", "well below that range"),
    (9375, "below", "just below the 5% to 6%", "well below that range"),
    (9617, "inside the range", "near the low end of the 5% to 6%", "well below that range"),
    (9703, "inside the range", "in the middle of the 5% to 6%", "well below that range"),
    (9834, "inside the range", "near the high end of the 5% to 6%", "well below that range"),
    (10031, "above", "just above the 5% to 6%", "well below that range"),
    (10359, "above", "well above the 5% to 6%", "just below that range"),
    (10620, "above", "well above the 5% to 6%", "in the middle of that range"),
])
def test_the_returns_move_against_the_cost_of_capital(live, ebitda, place, first, second):
    word, full, answer = live.after([(EBITDA, ebitda)], *(("Receipt", row, "F") for row in (
        "return_against_capital", "full_return_against_capital")), ("Receipt", "answer", "B"))
    assert word == place and first in answer and second in answer
    assert full == ("inside the range" if "middle" in second else "below")


def test_the_warning_beside_the_verdict_follows_the_outage_view(live):
    where = "Receipt", "return_against_capital", "I"
    assert live.after([], where) == [
        "The planned verdict, but only just: 5.2% becomes 4.7% without the 2022 outage credits, below the range"]
    assert live.after([(EBITDA, 9750)], where)[0].startswith("The planned verdict. Holds: ")


@pytest.mark.parametrize(("change", "check"), [
    ((("Receipt", "cost_test", "F"), 700), "check_averages"),
    ((("Receipt", "deal_return_2025", "F"), 0.06), "check_averages"),
    ((("Peers", "margin_change", "F"), 0), "check_averages"),
    ((("Receipt", "shaw_leases", "D"), 0), "check_price"),
    ((("Results", "Shaw.consideration.2023-04-03.RCI_AR23", "D"), 20493), "check_price"),
    ((result("revenue", 2024), 20614), "check_ebitda"),
    ((result("operating_costs", 2025), -11882), "check_ebitda"),
    ((("Receipt", "cost_test", "D"), 1000), "check_cost_test"),
    ((("Receipt", "combined_costs_2022", "G"), 11000), "check_cost_test"),
    ((("Receipt", "margin_test", "E"), 1000), "check_margin_test"),
    ((("Receipt", "extra_profit", "E"), 1500), "check_return"),
    ((("Receipt", "price", "F"), 20000), "check_return"),
    ((("Receipt", "deal_return_new_depreciation", "D"), 0.06), "check_new_return"),
    ((("Receipt", "deal_return_full_depreciation", "E"), 0.04), "check_full_return"),
    ((("Receipt", "deal_return_full_depreciation", "F"), 0.04), "check_averages"),
    ((("Receipt", "eps_adjusted_with_depreciation", "F"), 5.09), "check_eps"),
    ((("Receipt", "eps_adjusted_with_depreciation", "E"), 0.343), "check_eps"),
    ((("Receipt", "deal_return_outage", "D"), 0.06), "check_outage"),
    ((("Receipt", "deal_return_consent_fees", "E"), 0.06), "check_consent_fees"),
    ((("Receipt", "full_return_against_capital", "F"), "inside the range"), "check_formulas_receipt"),
    ((("Results", "Rogers.shaw_costs.FY2021.RCI_AR22", "D"), 0), "check_results"),
    ((("Results", "control_total", "D"), "=SUM(Results!D6:D170)"), "check_results"),
    ((("Results", "Rogers.revenue.FY2024.RCI_AR24", "D"), "=20604"), "check_results"),
    ((("Inputs", "general.tax_rate", "D"), 0.163), "check_frozen"),
    ((("Inputs", "Deal.promise_synergies.2021-03-15", "D"), 500), "check_frozen"),
    ((("Inputs", "CIBC.wacc_low.2021-03-12", "D"), 0.07), "check_frozen"),
    ((("Peers", "cost_growth", "D"), 0.05), "check_peers"),
    ((("Peers", "adjusted_ebitda_growth_2024", "E"), 0), "check_peers"),
    ((("Forecast", "ebitda", "E"), 9000), "check_forecast"),
    ((("Forecast", "revenue", "E"), 20000), "check_forecast"),
    ((("Scenarios", "selector", "D"), 2), "check_scenario"),
    ((("Deal", "goodwill", "D"), 9000), "check_frozen"),
    ((("Receipt", "margin_test", "D"), "n/a"), "check_margin_test"),
])
def test_breaks_fail_the_receipt_checks(live, change, check):
    wanted = ("Receipt", check, "F"), ("Receipt", "receipt_checks", "F"), ("Receipt", "answer", "B")
    own, every, answer = live.after([change], *wanted)
    assert (own, every) == (0, 0)
    assert isinstance(answer, int) or answer.startswith("CHECKS FAIL")
    assert live.after([], ("Receipt", "receipt_checks", "F")) == [1]


def typed(id, value):
    return [(("Results", id, "D"), value)]


def on_receipt(id, value, columns):
    return [(("Receipt", id, c), value) for c in columns]


PEER_ROWS = [f"{name}_{step}_report" for name in ("revenue", "costs", "adjusted_ebitda")
             for step in ("2022_in_23", "2023_in_23", "2023_in_24", "2024_in_24")]

# The 36 careless edits a reviewer tried on December 28, 2026. The checks then caught 11 of them.
REVIEWED = {
    "return typed over": on_receipt("deal_return", 0.07, "D"),
    "margin test typed over": on_receipt("margin_test", 900, "E"),
    "actual costs from 2023": on_receipt("actual_costs", "=-{Results:Rogers.operating_costs.FY2023.RCI_AR23}", "DEFG"),
    "cost growth swapped between the peers": [
        (("Peers", "cost_growth", c), f"=(1+{{Peers:costs_growth_2023@{o}}})*(1+{{Peers:costs_growth_2024@{o}}})-1") for c, o in ("DE", "ED")],
    "average replaced by TELUS": [(("Peers", "cost_growth", "F"), "={Peers:cost_growth@E}")],
    "a deal cost dropped": on_receipt(
        "shaw_costs", "=-({Results:Rogers.shaw_costs.FY2022.RCI_AR23}+{Results:Rogers.shaw_costs.FY2024.RCI_AR24})", "D"),
    "Freedom's cash forgotten": typed("Shaw.net_cash_paid.2023-04-03.RCI_AR23", 19033),
    "Rogers' 2024 costs mistyped": typed("Rogers.operating_costs.FY2024.RCI_AR24", -10897),
    "scenario left on 3": [(("Scenarios", "selector", "D"), 3)],
    "Shaw revenue mistyped": typed("Shaw.revenue_wireline.FY2022.SHAW_AR22", 4710),
    "917 with the wrong sign": typed("Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24", 917),
    "917 typed 719": typed("Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24", -719),
    "TELUS 2022 EBITDA mistyped": typed("TELUS.adjusted_ebitda.FY2022.T_AR23", 5784),
    "BCE 2024 costs mistyped": typed("BCE.operating_costs.FY2024.BCE_AR24", -12788),
    "Shaw's whole EBITDA used for cable": typed("Shaw.adjusted_ebitda_wireline.FY2022.SHAW_AR22", 2534),
    "Shaw depreciation typed over": on_receipt("shaw_depreciation", 500, "DEF"),
    "Shaw depreciation mistyped": typed("Shaw.depreciation_amortization.FY2022.SHAW_AR22", -1918),
    "Shaw long-term debt mistyped": typed("Shaw.long_term_debt.2023-04-03.RCI_AR23", -526),
    "two deal costs with the wrong sign": typed("Rogers.shaw_costs.FY2023.RCI_AR23", 320)
        + typed("Rogers.shaw_costs.FY2022.RCI_AR23", 192),
    "adjusted EPS taken from 2023": typed("Rogers.adjusted_eps_basic.FY2024.RCI_AR24", 4.6),
    "leverage 6.2 for 5.1": typed("Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223", 6.2),
    "claim typed 600": typed("Rogers.synergies_reported.2024-03-31.RCI_Q124", 600),
    "closing year mistyped": typed("Deal.closing_date.2023-04-03.RCI_AR23", 2022.25),
    "savings verdict typed over": on_receipt("saving_verdict", VISIBLE, "F"),
    "EPS verdict typed over": on_receipt("eps_reported", MET, "H"),
    "cost of capital typed": on_receipt("cost_of_capital_low", 0.07, "D") + on_receipt("cost_of_capital_high", 0.08, "D"),
    "BCE 2024 revenue row pointing at 2023": [(("Peers", "revenue_2024_in_24_report", "D"), "={Results:BCE.revenue.FY2023.BCE_AR24}")],
    "peers swapped at source": [(("Peers", row, c), ("formula of", ("Peers", row, o))) for row in PEER_ROWS for c, o in ("DE", "ED")],
    "reported EPS from 2023": [(("Forecast", "actual_eps", "F"), "={Results:Rogers.eps_basic.FY2023.RCI_AR23}")],
    "forecast without Shaw from 2022": on_receipt("eps_adjusted", "={Accretion:eps_alone@G}", "G"),
    "cash flow over the wrong share count": [(
        ("Forecast", "actual_cash_flow_per_share", "F"),
        "={Results:Rogers.operating_cash_flow.FY2024.RCI_AR24}/{Results:Rogers.weighted_shares_basic.FY2022.RCI_AR23}")],
    "payout mistyped": typed("Rogers.payout_free_cash_flow.FY2024.RCI_AR24", 0.252)
        + typed("Rogers.payout_net_income.FY2024.RCI_AR24", 0.28),
    "total paid typed over": on_receipt("price_paid", 20000, "D"),
    "pass cells typed as 1": on_receipt("deal_return", 0.07, "D")
        + [(("Receipt", f"check_{i}", "F"), 1) for i in ("averages", "return", "full_return", "new_return", "outage", "consent_fees")],
    "Forecast revenue from 2023": [(("Forecast", "revenue", "F"), "={Results:Rogers.revenue.FY2023.RCI_AR23}")],
    "Forecast leverage typed": [(("Forecast", "leverage", "F"), 3.5)],
}


@pytest.mark.parametrize("name", REVIEWED)
def test_the_reviewers_breaks_are_caught(live, name):
    changes = [(where, live.cell(*value[1]).Formula if isinstance(value, tuple) else value) for where, value in REVIEWED[name]]
    assert live.after(changes, ("Receipt", "receipt_checks", "F")) == [0]


def test_there_are_36_reviewed_breaks_and_everything_is_put_back(live):
    assert len(REVIEWED) == 36
    assert live.after([], ("Receipt", "receipt_checks", "F")) == [1]
