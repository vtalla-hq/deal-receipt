"""The final workbook. The first part reads saved values and runs anywhere. The last part changes inputs in real Excel."""
import faulthandler
import io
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
    price = bought("net_cash_paid") + bought("share_consideration") - owed \
        - sum(rogers("shaw_costs", y) for y in (2022, 2023, 2024))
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
                ("deal_return_new_depreciation", name): (ebitda_now - alone - new) * keep / price}
        media = later["Rogers", "adjusted_ebitda_media", "FY2025", "RCI_AR25"] \
            - later["Rogers", "adjusted_ebitda_media", "FY2024", "RCI_AR25"]
        out["deal_return_2025", name] = (rogers("adjusted_ebitda", 2025) - media - alone - old) * keep \
            / (price - rogers("shaw_costs", 2025))
        tests = out["cost_test", name], out["margin_test", name]
        target = fact["Deal", "promise_synergies", "2021-03-15"]
        out["saving_verdict", name] = VISIBLE if min(tests) >= target else PARTLY if min(tests) > 0 else HIDDEN
    # The price's parts and the figures to compare with stand in the first column.
    out |= {("net_cash_paid", "BCE"): bought("net_cash_paid"), ("share_consideration", "BCE"): bought("share_consideration"),
            ("shaw_borrowings", "BCE"): -bought("short_term_borrowings") - bought("long_term_debt_current")
            - bought("long_term_debt"),
            ("shaw_leases", "BCE"): -bought("lease_liabilities_current") - bought("lease_liabilities"),
            ("shaw_costs", "BCE"): -sum(rogers("shaw_costs", y) for y in (2022, 2023, 2024)),
            ("cost_of_capital_low", "BCE"): fact["CIBC", "wacc_low", "2021-03-12"],
            ("cost_of_capital_high", "BCE"): fact["CIBC", "wacc_high", "2021-03-12"],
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


VERDICTS = {"synergies": CLAIMED, "eps_reported": NOT_MET, "eps_adjusted": MET,
            "eps_adjusted_with_depreciation": "added later, not a verdict", "cash_flow_per_share": MET, "leverage": MET,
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
    return differences(table(sheet, 4), promises) + differences(table(sheet, peers), figures)


def test_receipt_figures_and_verdicts_worked_out_again(values):
    assert receipt_differences(values) == []


@pytest.mark.parametrize(("id", "column"), [("cost_test", 3), ("deal_return", 5), ("deal_return_new_depreciation", 4),
                                            ("shaw_leases", 3), ("eps_reported", 7), ("eps_adjusted", 6),
                                            ("deal_return_full_depreciation", 5), ("eps_adjusted_with_depreciation", 5)])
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
    answer, spread = values["Receipt"]["B2"].value, values["Receipt"]["B3"].value
    assert answer.startswith("Rogers reported the $1.0 billion a year of savings it promised.")
    order = list(receipt)
    assert order.index("deal_return_full_depreciation") == order.index("deal_return") + 1
    assert order.index("eps_adjusted_with_depreciation") == order.index("eps_adjusted") + 1
    assert order.index("deal_return_new_depreciation") > order.index("cable_cost_test")
    assert f"{receipt['deal_return_full_depreciation'][5].value:.1%}" in answer
    for column, text in ((3, spread), (4, spread), (5, answer)):
        assert f"{receipt['deal_return'][column].value:.1%}" in text
    assert "Not investment advice. Not connected to Rogers or Shaw." in spread


# ---- real Excel: change an input, read the verdict, put the input back

class Live:
    def __init__(self, book):
        self.book = book
        sheets = load(False)
        self.rows = {name: {i: line[0].row for i, line in lines(sheets[name]).items()} for name in (*NEW_SHEETS, *SHEETS)}
        self.rows["Receipt"]["answer"] = 2

    def cell(self, sheet, id, column):
        return self.book.Worksheets(sheet).Range(f"{column}{self.rows[sheet][id]}")

    def after(self, changes, *wanted):
        """The wanted cells, as (sheet, id, column), while the changed cells hold other values."""
        before = [(self.cell(*where), self.cell(*where).Formula) for where, _ in changes]
        try:
            for where, value in changes:
                self.cell(*where).Value = value
            self.book.Application.Calculate()
            return [self.cell(*where).Value for where in wanted]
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


def result(line, year, doc=None, entity="Rogers"):
    return "Results", f"{entity}.{line}.FY{year}.{doc or f'RCI_AR{max(year, 2023) - 2000}'}", "D"


SAID = "Results", "Rogers.synergies_reported.2024-03-31.RCI_Q124", "D"
LEVERAGE = "Results", "Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223", "D"
CLOSED = "Results", "Deal.closing_date.2023-04-03.RCI_AR23", "D"
EPS, ADJUSTED = "eps_basic", "adjusted_eps_basic"
UPLIFT = result("shaw_fair_value_depreciation", 2024)


@pytest.mark.parametrize(("row", "changes", "verdict"), [
    ("synergies", [(SAID, 999)], NOT_MET),
    ("synergies", [(SAID, 1500)], CLAIMED),
    ("eps_reported", [(result(EPS, 2024), 3.34)], NOT_MET),  # above 2022, below rogers_alone
    ("eps_reported", [(result(EPS, 2024), 4.68)], MET),
    ("eps_reported", [(result(EPS, 2024), 4.68), (result(EPS, 2022), 4.69)], NOT_MET),  # above rogers_alone, below 2022
    ("eps_adjusted", [(result(ADJUSTED, 2024), 4.60)], NOT_MET),
    ("eps_adjusted", [(result(ADJUSTED, 2022), 5.10)], NOT_MET),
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
    """With none of it, both added rows fall back to the figures above them, and no verdict changes."""
    pairs = [("eps_adjusted_with_depreciation", "eps_adjusted", "F"), ("deal_return_full_depreciation", "deal_return", "F")]
    wanted = [("Receipt", row, column) for *rows, column in pairs for row in rows]
    verdicts = [("Receipt", row, "H") for row in VERDICTS]
    shown = live.after([(UPLIFT, 0)], *wanted, *verdicts)
    assert abs(shown[0] - shown[1]) < CLOSE and abs(shown[2] - shown[3]) < CLOSE
    assert shown[4:] == list(VERDICTS.values())


def test_the_notes_follow_the_figures(live):
    where = ("Receipt", "synergies", "I"), ("Receipt", "cost_test", "I")
    exact, nothing = live.after([], *where)
    assert "more than $1 billion; Rogers reported exactly that" in exact and nothing.endswith("gives 82, almost nothing")
    more, some = live.after([(SAID, 1100), (result("operating_costs", 2024), -10700)], *where)
    assert "exactly" not in more and "almost nothing" not in some


COSTS, EBITDA = result("operating_costs", 2024), result("adjusted_ebitda", 2024)


@pytest.mark.parametrize(("changes", "verdict", "words"), [
    ([(COSTS, -10600), (EBITDA, 10150)], VISIBLE, "show a gain that size"),
    ([(COSTS, -10600)], PARTLY, "show part of that"),  # the cost test alone reaches the promise
    ([(COSTS, -11700)], HIDDEN, "don't show it"),
    ([(EBITDA, 9000)], HIDDEN, "don't show it"),
])
def test_the_saving_verdict_flips(live, changes, verdict, words):
    shown, answer = live.after(changes, ("Receipt", "saving_verdict", "F"), ("Receipt", "answer", "B"))
    assert shown == verdict and words in answer


@pytest.mark.parametrize(("ebitda", "place"), [(9000, "below"), (9617, "inside the range"), (10500, "above")])
def test_the_return_moves_against_the_cost_of_capital(live, ebitda, place):
    assert live.after([(EBITDA, ebitda)], ("Receipt", "return_against_capital", "F")) == [place]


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
