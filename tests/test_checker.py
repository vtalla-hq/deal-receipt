import subprocess
import sys

import openpyxl
import pytest

from checker import compare, receipt, recompute


@pytest.fixture
def inp():
    return recompute.Inputs()


RIGHT_TERMINAL = recompute.terminal_cash_flow
RIGHT_PARTS = receipt.price_parts
ROGERS_ALONE = 7  # where write_final puts that column
GRIDS = [("growth", "cost of capital", (0.005, 0.005)), ("cost of capital", "synergy", (0.005, 500)),
         ("deal debt", "synergy", (0.01, 500))]


def write_workbook(path, inp):
    """A plain workbook in the contract's layout, holding the recomputation of these inputs."""
    book = openpyxl.Workbook()
    book.remove(book.active)
    years = [*recompute.HISTORY, *recompute.FORECAST]
    for name, columns in recompute.model(inp).items():
        sheet = book.create_sheet(name)
        for place, year in enumerate(years):
            sheet.cell(4, 4 + place, year)
        ids = list(dict.fromkeys(row for values in columns.values() for row in values))
        ids.sort(key=lambda row: row.startswith("closing_"))
        header = 5 + sum(not row.startswith("closing_") for row in ids)
        if name == "ProForma":
            for place, title in enumerate(compare.CLOSING):
                sheet.cell(header, 4 + place, title)
        for place, row in enumerate(ids):
            number = 5 + place + row.startswith("closing_")
            sheet.cell(number, 1, row)
            for column, values in columns.items():
                if row in values:
                    order = ["value"] if column == "value" else compare.CLOSING if column in compare.CLOSING else years
                    sheet.cell(number, 4 + order.index(column), values[row])
    sheet = book.create_sheet("Scenarios")
    table = recompute.scenario_table(inp)
    sheet.cell(4, 1, "number")
    for place, title in enumerate(table[1]):
        sheet.cell(4, 3 + place, title)
    for number, values in table.items():
        sheet.append([number, inp.scenarios[number]["name"], *values.values()])
    sheet = book.create_sheet("Sensitivity")
    base = recompute.base_levels(inp)
    for across, down, steps in GRIDS:
        sheet.append(["", f"Across: {across}", "Level", *(base[compare.AXES[across]] + steps[0] * n for n in (-1, 0, 1))])
        sheet.append(["", f"Down: {down}"])
        for n in (-1, 0, 1):
            level = base[compare.AXES[down]] + steps[1] * n
            values = [recompute.grid(inp, **{compare.AXES[across]: steps[0] * m, compare.AXES[down]: steps[1] * n})[1]
                      for m in (-1, 0, 1)]
            sheet.append([f"{across} {n}", level, "", *values])
        sheet.append([])
    for headers, table in compare.TABLES.items():
        sheet.append(["", "", "", *headers])
        sheet.append(["", "Live scenario"])
        for rate, values in table(inp).items():
            sheet.append([f"{headers[0]} {rate:.4f}", rate, "", *values.values()])
        sheet.append([])
    book.create_sheet("Checks").append(["all_checks", "Every check passes", 1, 0, 1])
    book.save(path)


@pytest.fixture
def workbook(tmp_path, inp):
    path = tmp_path / "model.xlsx"
    write_workbook(path, inp)
    return path


def change(path, sheet, row, column, value):
    book = openpyxl.load_workbook(path)
    cells = next(r for r in book[sheet].iter_rows() if r[0].value == row)
    cells[column].value = value(cells[column].value)
    book.save(path)


# --- The recomputation holds together ---

def test_no_rule_is_broken_in_any_scenario(inp):
    assert len(inp.scenarios) == 7
    assert recompute.problems(inp) == []


def test_no_synergy_path_equals_scenario_2(inp):
    base, without = recompute.model(inp, 1), recompute.model(inp, 2)
    for year in recompute.MERGED:
        assert base["Accretion"][year]["eps_no_synergies"] == pytest.approx(
            without["Accretion"][year]["eps_merged"], abs=0.001)


def test_figures_worked_out_by_hand(inp):
    m = recompute.model(inp)
    # Rogers 2021E: 13,916 x 1.04; 42% of it; 19,422 x 4.09% + 70 of lease interest
    rogers = m["Rogers"]["2021E"]
    assert rogers["revenue"] == pytest.approx(14472.64)
    assert rogers["ebitda"] == pytest.approx(6078.5088)
    assert rogers["interest"] == pytest.approx(-864.3598)
    # Shaw 2021E: 4,250 + 1,166 x 1.10, less eliminations of 9 on 5,416
    assert m["Shaw"]["2021E"]["revenue"] == pytest.approx(5532.6 * 5407 / 5416)
    # 441,943,379 shares at $40.50 + 56,666,075 at $16.20; 12,000,000 preferred shares at $25
    deal = m["Deal"]["value"]
    assert deal["cash_to_shareholders"] == pytest.approx(17898.706850 + 917.990415)
    assert deal["preferred_redemption"] == pytest.approx(300)
    # 14,395,443 shares fewer than in August 2020, at $23.82
    assert m["Shaw"]["2021E"]["buybacks"] == pytest.approx(-342.899452, abs=1e-5)
    assert [m["Shaw"][y]["buybacks"] for y in recompute.MERGED] == [0] * 6
    # Shaw FY2020: 4,748 of debt + 1,270 of leases + 300 of preferred shares - 763 of cash + the buybacks
    assert m["Comps"]["value"]["net_debt_at_announcement"] == pytest.approx(5555 + 342.899452)
    assert deal["ev_paid"] == pytest.approx(20193.683254 + 104.043958 + 5897.899452, abs=0.01)
    # (5,613 - 4,548) x 73.7%
    assert deal["goodwill_debt_at_fair_value"] - deal["goodwill"] == pytest.approx(784.905)
    # Net debt of 18,773 and 5,255, the buybacks and the new debt, less 1,101, over 5,857 + 2,391
    assert m["ProForma"]["value"]["leverage_2020"] == pytest.approx(
        (18773 + 5255 + 342.899452 + deal["new_debt"] - 1101) / 8248)
    # Dividends of $2.00 on 528.64 million shares
    assert m["ProForma"]["2024E"]["payout"] == pytest.approx(1057.282941 / m["ProForma"]["2024E"]["net_income"])
    # 2022E and 2023E: 25% and 75% of $1,000m saved, 60% and 40% of $1,000m spent
    assert [m["ProForma"][y]["synergies"] for y in recompute.MERGED[:3]] == [250, 750, 1000]
    assert [m["ProForma"][y]["integration"] for y in recompute.MERGED[:3]] == [-600, -400, 0]


def test_valuation_worked_out_by_hand(inp):
    m = recompute.model(inp)
    one, last = m["DCF"]["value"], m["Shaw"]["2027E"]
    rate = (0.05381 + 0.05414645) / 2
    assert one["wacc"] == pytest.approx(rate)
    # The first flow is half a year after closing; 2021E isn't valued
    assert "pv_fcf" not in m["DCF"]["2021E"]
    assert [m["DCF"][y]["discount_factor"] for y in recompute.MERGED] == pytest.approx(
        [1 / (1 + rate) ** n for n in (0.5, 1.5, 2.5, 3.5, 4.5, 5.5)])
    # Depreciation is 1,217 on each 5,407 of revenue, tax 26.3%, and fixed assets grow 1%
    assert one["terminal_fcf"] == pytest.approx(
        (last["ebitda"] - last["revenue"] * 1217 / 5407) * 0.737 + last["change_working_capital"]
        - last["fixed_assets"] * 0.01 / 1.01)
    assert one["pv_terminal_growth"] == pytest.approx(one["terminal_fcf"] * 1.01 / (rate - 0.01) / (1 + rate) ** 5.5)
    assert one["pv_terminal_multiple"] == pytest.approx(9 * last["ebitda"] / (1 + rate) ** 6)
    # $6.5bn over five years
    assert m["Returns"]["value"]["extra_investment_cost"] == pytest.approx(
        1300 * sum(1 / (1 + rate) ** n for n in (0.5, 1.5, 2.5, 3.5, 4.5)))


def test_implied_growth_gives_the_multiple_method_its_value(inp):
    one = recompute.model(inp)["DCF"]["value"]
    at_implied = recompute.model(inp, growth_add=one["implied_growth"] - one["growth"])["DCF"]["value"]
    assert at_implied["ev_growth"] == pytest.approx(one["ev_multiple"])


def test_growth_lever_reaches_growth_after_2027(inp):
    assert recompute.model(inp, 6)["DCF"]["value"]["growth"] == pytest.approx(0)
    assert recompute.model(inp, growth_add=-0.01)["Shaw"] == recompute.model(inp)["Shaw"]


def test_options_out_of_the_money_cost_nothing(inp):
    inp.facts["Shaw.options_exercise_price.FY2020"] = 50
    m = recompute.model(inp)
    assert m["Deal"]["value"]["options_cost"] == 0
    assert m["DCF"]["value"]["diluted_shares"] == pytest.approx(498.609454)


def test_a_year_late_moves_synergies_and_costs(inp):
    late = recompute.model(inp, 4)["ProForma"]
    assert [late[y]["synergies"] for y in recompute.MERGED[:4]] == [0, 250, 750, 1000]
    assert [late[y]["integration"] for y in recompute.MERGED[:4]] == [0, -600, -400, 0]


@pytest.mark.parametrize("method", ["", "_multiple"])
def test_needed_synergies_bring_net_value_to_zero(inp, method):
    base = recompute.model(inp)["Returns"]["value"]
    needed = base[f"synergies_needed{method}"]
    # The multiple rises as the run-rate falls, so the integration bill stays at $1,000m.
    at_needed = recompute.model(inp, synergy_add=needed - 1000, integration_multiple=1000 / needed)["Returns"]["value"]
    assert at_needed["value_integration"] == pytest.approx(base["value_integration"])
    assert at_needed[f"net_value{method}"] == pytest.approx(0, abs=1e-6)


def test_break_even_works_when_nothing_is_saved(inp):
    one = recompute.model(inp, 2)["Returns"]["value"]
    assert one["value_savings"] == one["value_integration"] == 0
    per_dollar = recompute.model(inp)["Returns"]["value"]["value_savings"] / 1000
    assert one["synergies_needed"] == pytest.approx(-one["net_value"] / per_dollar)


def test_grids_at_rest_equal_the_base_case(inp):
    m = recompute.model(inp)
    assert recompute.grid(inp, wacc_add=0, growth_add=0)[1] == m["DCF"]["value"]["value_per_share"]
    assert recompute.grid(inp, synergy_add=0, wacc_add=0)[1] == m["Returns"]["value"]["net_value"]
    assert recompute.grid(inp, synergy_add=0, debt_rate_add=0)[1] == m["Accretion"]["2024E"]["accretion"]
    middle = list(recompute.cost_of_capital_table(inp).values())[1]
    assert middle["synergies_needed"] == m["Returns"]["value"]["synergies_needed"]


def test_spare_cash_repays_deal_debt_then_rogers_debt_then_builds_up(inp):
    y = recompute.model(inp, synergy_add=20000)["ProForma"]
    opening = recompute.model(inp)["Rogers"]["2021E"]["debt"]
    assert y["2022E"]["debt_deal"] > 0 and y["2022E"]["debt_rogers"] == opening
    assert y["2027E"]["debt_deal"] == y["2027E"]["debt_rogers"] == 0
    assert y["2027E"]["debt_shaw"] > 0 and y["2027E"]["cash"] > 878
    assert max(abs(y[year]["balance_check"]) for year in recompute.MERGED) < 0.001


# --- A broken input is caught ---

def test_a_changed_fact_is_caught(inp, workbook):
    inp.facts["Shaw.goodwill.FY2020"] += 1
    assert any(p.startswith("Shaw 2020A assets") for p in recompute.problems(inp))
    assert any(miss.startswith("Shaw goodwill 2020A") for miss in compare.compare(workbook, inp).misses)


def test_a_changed_assumption_is_caught(inp, workbook):
    inp.assumptions["rogers.growth", "2023E"]["value"] = "0.031"
    misses = compare.compare(workbook, inp).misses
    assert any(miss.startswith("Rogers revenue 2023E") for miss in misses)
    assert not any("2022E" in miss and miss.startswith("Rogers") for miss in misses)


def test_a_line_left_out_of_a_balance_sheet_is_caught(inp, monkeypatch):
    monkeypatch.setitem(recompute.GROUPS["Shaw"], "other_assets", ["other_long_term_assets"])
    found = recompute.problems(inp)
    assert any("Shaw 2024E balance sheet" in p for p in found)
    assert any("ProForma 2024E balance sheet" in p for p in found)


def test_wrong_goodwill_is_caught(inp, monkeypatch):
    right = recompute.deal_terms

    def wrong(*args):
        deal = right(*args)
        deal["value"]["goodwill"] += 1
        return deal

    monkeypatch.setattr(recompute, "deal_terms", wrong)
    assert any("ProForma Closing balance sheet" in p for p in recompute.problems(inp))


def test_buybacks_left_out_of_equity_are_caught(inp, monkeypatch):
    right = recompute.standalone

    def wrong(*args):
        years = right(*args)
        for year in recompute.FORECAST if "buybacks" in years["2021E"] else []:
            years[year]["equity"] += recompute.buybacks(inp)
            recompute.add_totals(years[year])
        return years

    monkeypatch.setattr(recompute, "standalone", wrong)
    assert any("Shaw 2021E balance sheet" in p for p in recompute.problems(inp))


def test_a_rate_too_close_to_growth_is_caught(inp):
    inp.assumptions["dcf.terminal_growth", "all"]["value"] = "0.035"
    assert any("too close to growth" in p for p in recompute.problems(inp))


@pytest.mark.parametrize("rule, broken, missed, untouched", [
    # 2027's own free cash flow runs for ever.
    ("terminal_cash_flow", lambda inp, last, growth: (
        last["ebitda"] - 0.263 * (last["ebitda"] + last["depreciation"]) + last["capex"] + last["lease_principal"]
        + last["change_working_capital"]), "DCF terminal_fcf value", "DCF pv_fcf 2027E"),
    # Growth is free.
    ("terminal_cash_flow", lambda inp, last, growth: (
        (last["ebitda"] + last["depreciation"]) * 0.737 + last["change_working_capital"]),
     "DCF terminal_fcf value", "DCF pv_terminal_multiple value"),
    # Growth is paid for, but always at the base rate, so only the grid's other columns and scenarios 6 and 7 are wrong.
    ("terminal_cash_flow", lambda inp, last, growth: RIGHT_TERMINAL(inp, last, 0.01),
     "Sensitivity value_per_share at growth_add 0.015", "DCF terminal_fcf value"),
    # The integration bill shrinks with the synergies.
    ("break_even", lambda gap, bill, savings: -gap / (savings + bill / 1000), "Returns synergies_needed value",
     "Returns net_value value"),
    ("buybacks", lambda inp: 0.0, "Shaw buybacks 2021E", "Rogers debt 2021E"),
    # The old valuation date, a year before closing.
    ("years_from_closing", lambda year: recompute.MERGED.index(year) + 1.5, "DCF discount_factor 2022E",
     "DCF fcf 2022E"),
    ("growth_after_2027", lambda inp, lever: inp.assumption("dcf.terminal_growth"), "Scenarios 6 net_value",
     "Scenarios 1 net_value"),
])
def test_a_workbook_that_breaks_a_rule_is_caught(tmp_path, inp, monkeypatch, rule, broken, missed, untouched):
    with monkeypatch.context() as patch:
        patch.setattr(recompute, rule, broken)
        write_workbook(tmp_path / "wrong.xlsx", inp)
    misses = compare.compare(tmp_path / "wrong.xlsx").misses
    assert any(miss.startswith(missed) for miss in misses)
    assert not any(miss.startswith(untouched) for miss in misses)


# --- The comparison ---

def test_a_matching_workbook_passes(workbook):
    result = compare.compare(workbook)
    assert result.misses == []
    m = recompute.model(recompute.Inputs())
    cells = sum(len(values) for columns in m.values() for values in columns.values())
    assert result.compared == cells + 7 * 10 + 3 * 9 + 3 * 5 + 2 * 3 + 1


@pytest.mark.parametrize("sheet, row, column, value, caught", [
    ("Shaw", "working_assets", 5, lambda v: v + 0.002, True),
    ("Shaw", "working_assets", 5, lambda v: v + 0.0005, False),
    ("ProForma", "closing_equity", 6, lambda v: v + 0.002, True),
    ("Accretion", "accretion", 8, lambda v: v + 0.000002, True),
    ("Scenarios", 7, 7, lambda v: v + 0.002, True),
    ("Deal", "goodwill", 3, lambda v: "#REF!", True),
    ("Deal", "goodwill", 3, lambda v: None, True),
    ("Sensitivity", "cost of capital 0", 3, lambda v: v + 0.002, True),
    ("Sensitivity", "Net value, growth 0.0600", 6, lambda v: v + 0.002, True),
    ("Sensitivity", "With synergies 0.0409", 1, lambda v: 0.041, True),
    ("Checks", "all_checks", 4, lambda v: 0, True),
])
def test_a_changed_cell_is_caught(workbook, sheet, row, column, value, caught):
    change(workbook, sheet, row, column, value)
    misses = compare.compare(workbook).misses
    assert len(misses) == caught
    assert all(miss.startswith(sheet if sheet == "Sensitivity" else f"{sheet} {row}") for miss in misses)


@pytest.mark.parametrize("header, miss", [
    ("Across: deal debt", "Sensitivity grid of debt_rate_add and synergy_add: found 0 times"),
    ("Without synergies", "Sensitivity table of With synergies: found 0 times"),
])
def test_a_missing_table_is_caught(workbook, header, miss):
    book = openpyxl.load_workbook(workbook)
    next(cell for row in book["Sensitivity"].iter_rows() for cell in row if cell.value == header).value = ""
    book.save(workbook)
    assert compare.compare(workbook).misses == [miss]


def test_a_missing_row_and_a_repeated_row_are_caught(workbook):
    change(workbook, "Deal", "goodwill", 0, lambda v: "fees")
    misses = compare.compare(workbook).misses
    assert "Deal goodwill value: missing row" in misses
    assert "Deal fees value: row id is used twice" in misses


def run(path):
    return subprocess.run([sys.executable, compare.__file__, str(path)], check=False, capture_output=True, text=True)


def test_exit_codes(workbook, tmp_path):
    assert run(workbook).returncode == 0
    change(workbook, "Deal", "goodwill", 3, lambda v: v + 1)
    broken = run(workbook)
    assert broken.returncode == 1 and "Deal goodwill value" in broken.stdout
    openpyxl.Workbook().save(tmp_path / "empty.xlsx")
    assert run(tmp_path / "empty.xlsx").returncode == 1
    assert run(tmp_path / "nowhere.xlsx").returncode == 1


def test_every_tight_tolerance_belongs_to_a_row(inp):
    sheets = [*recompute.model(inp).values(), *receipt.receipt(inp, receipt.Later()).values()]
    rows = {row for columns in sheets for values in columns.values() for row in values}
    assert compare.RATIOS <= rows | set(recompute.scenario_table(inp)[1]) | {"difference_share"}


@pytest.mark.skipif(not compare.WORKBOOK.exists(), reason="the announcement-day workbook hasn't been built yet")
def test_the_real_workbook_matches():
    result = compare.compare()
    assert result.compared and result.misses == []


# --- The final sheets ---

FINAL = compare.ROOT / "model" / "final" / "deal_receipt.xlsx"


@pytest.fixture
def later():
    return receipt.Later()


def write_final(path, inp, later):
    """The frozen sheets and the final ones, each table under its own header row, as the contract lays them out."""
    write_workbook(path, inp)
    book = openpyxl.load_workbook(path)
    for name, columns in receipt.receipt(inp, later).items():
        sheet = book.create_sheet(name)
        for _ in range(3):
            sheet.append([name])
        previous = None
        for row in dict.fromkeys(row for values in columns.values() for row in values):
            titles = [column for column in columns if row in columns[column]]
            if titles != previous:
                sheet.append(["", "", "", *titles])
                previous = titles
            sheet.append([row, "label", "unit", *(columns[column][row] for column in titles)])
    sheet = book.create_sheet("Results")
    for _ in range(3):
        sheet.append(["Results"])
    sheet.append(["Id", "Figure", "Value"])
    for key in sorted(later.facts):
        sheet.append([key, "label", later.facts[key]])
    sheet.append(["control_total", "label", sum(later.facts.values())])
    book.save(path)


@pytest.fixture
def final(tmp_path, inp, later):
    path = tmp_path / "receipt.xlsx"
    write_final(path, inp, later)
    return path


def test_the_plan_worked_out_by_hand(inp, later):
    sheets = receipt.receipt(inp, later)
    assert receipt.problems(later, sheets) == []
    got = sheets["Receipt"]
    # BCE's costs 11,847 to 12,206 to 11,788; TELUS's 9,878 to 10,830 to 10,859
    assert sheets["Peers"]["BCE"]["cost_growth"] == pytest.approx(11788 / 11847 - 1)
    assert sheets["Peers"]["TELUS"]["cost_growth"] == pytest.approx(10859 / 9878 - 1)
    # 9,003 of Rogers and 4,170 - 2,049 of Shaw wireline, against 10,987
    assert got["No peers"]["cost_test"] == pytest.approx(9003 + 2121 - 10987)
    assert got["BCE"]["cost_test"] == pytest.approx(11124 * 11788 / 11847 - 10987)
    gained = 9617 / 20604 - 8442 / 19566
    peers = (9831 / 21619 - 9454 / 21301 + 6724 / 17583 - 5874 / 15752) / 2
    assert got["Average"]["margin_test"] == pytest.approx((gained - peers) * 20604)
    # Net cash, shares, borrowings, leases and four years of costs
    price = 16903 + 1450 + (200 + 1000 + 3526) + (59 + 268) + (137 + 192 + 320 + 130)
    assert got["TELUS"]["price"] == price == 24185
    profit = (9617 - 6393 * 6724 / 5874 - 1198 * 4170 / 5461) * 0.737
    assert got["TELUS"]["deal_return"] == pytest.approx(profit / price)
    # 1,053 of depreciation in nine months is 1,404 a year
    assert got["TELUS"]["deal_return_new_depreciation"] == pytest.approx(
        (9617 - 6393 * 6724 / 5874 - 1404) * 0.737 / price)
    # 150 of credits back in 2022's profit, then 819 of consent fees on the price
    without_credits = (9617 - 6543 * 6724 / 5874 - 1198 * 4170 / 5461) * 0.737
    assert got["TELUS"]["deal_return_outage"] == pytest.approx(without_credits / price)
    assert got["TELUS"]["deal_return_consent_fees"] == pytest.approx(profit / (price + 819))
    assert got["Average"]["return_against_capital"] == "inside the range"
    assert {got[column]["full_return_against_capital"] for column in ("BCE", "TELUS", "Average")} == {"below"}
    assert got[receipt.FIRST]["shaw_borrowings"] == 4726 and got[receipt.FIRST]["shaw_leases"] == 327
    in_2025 = (9820 - (241 - 88) - 6393 * 6724 / 5874 - 1198 * 4170 / 5461) * 0.737
    assert got["TELUS"]["deal_return_2025"] == pytest.approx(in_2025 / (price + 89))
    assert got["No peers"]["margin_test"] is None
    # Rogers' 2022 equity, borrowings and leases, less cash of 463 and 12,837 set aside for the deal
    capital = 10092 + 2985 + 1828 + 29905 + 362 + 1666 - 463 - 12837
    assert sheets["Forecast"]["FY2022"]["actual_return_on_capital"] == pytest.approx((6393 - 2576) * 0.737 / capital)


def test_forecast_free_cash_flow_worked_out_by_hand(inp):
    m = recompute.model(inp)
    y = m["ProForma"]["2024E"]
    # Interest on the three debts alone; tax plus 26.3% of a fifteenth of the uplift
    prior = m["ProForma"]["2023E"]
    interest = prior["debt_rogers"] * 0.0409 + prior["debt_shaw"] * 224 / 4599 + prior["debt_deal"] * 0.031
    tax = -y["tax"] + 0.263 * m["Deal"]["value"]["uplift"] / 15
    assert receipt.forecast_free_cash_flow(inp, m, "2024E") == pytest.approx(y["ebitda"] + y["capex"] - interest - tax)


def test_the_verdicts(inp, later):
    verdicts = receipt.receipt(inp, later)["Receipt"]["verdict"]
    assert verdicts == {
        "synergies": "company says met, filings can't confirm", "eps_reported": "not met",
        "eps_adjusted": "met, on Rogers' own measure only",
        "cash_flow_per_share": "met", "leverage": "met", "payout": "not met", "rating": "met", "closing": "not met",
        "eps_adjusted_with_depreciation": "would not be met (added later)"}


def test_the_depreciation_rogers_leaves_out(inp, later):
    """By hand: 5.09 less 917 x 73.7% over the year's shares, and 917 x 73.7% less profit on a price of 24,185."""
    got = receipt.receipt(inp, later)["Receipt"]
    assert got["figure_2024"]["eps_adjusted_with_depreciation"] == pytest.approx(3.82, abs=0.01)
    lost = got["BCE"]["deal_return"] - got["BCE"]["deal_return_full_depreciation"]
    assert lost == pytest.approx(917 * 0.737 / 24185, abs=1e-6)


@pytest.mark.parametrize("key, value, row, verdict", [
    ("Rogers.synergies_reported.2024-03-31.RCI_Q124", 999, "synergies", "not met"),
    ("Rogers.eps_basic.FY2024.RCI_AR24", 3.34, "eps_reported", "not met"),  # above 2022, below Rogers alone
    ("Rogers.eps_basic.FY2024.RCI_AR24", 4.67, "eps_reported", "met"),
    ("Rogers.adjusted_eps_basic.FY2024.RCI_AR24", 4.66, "eps_adjusted", "not met"),
    ("Rogers.adjusted_eps_basic.FY2022.RCI_AR23", 5.1, "eps_adjusted", "not met"),  # above Rogers alone, below 2022
    ("Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223", 5.4, "leverage", "met"),
    ("Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223", 5.5, "leverage", "not met"),
    ("Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223", 6.2, "leverage", "not met"),
    ("Rogers.payout_net_income.FY2024.RCI_AR24", 0.29, "payout", "not met"),
    ("Rogers.payout_free_cash_flow.FY2024.RCI_AR24", 0.29, "payout", "not met"),
    ("Rogers.investment_grade_agencies.FY2024.RCI_AR24", 3, "rating", "not met"),
    ("Deal.closing_date.2023-04-03.RCI_AR23", 2022.4, "closing", "met"),
])
def test_a_verdict_follows_its_figure(inp, later, key, value, row, verdict):
    later.facts[key] = value
    assert receipt.receipt(inp, later)["Receipt"]["verdict"][row] == verdict


@pytest.mark.parametrize("cost, margin, verdict", [
    (1000, 1000, "visible in the accounts"), (999, 2000, "partly visible"), (1, 1, "partly visible"),
    (0, 2000, "not visible"), (2000, -1, "not visible")])
def test_the_saving_verdict_at_its_limits(cost, margin, verdict):
    assert receipt.saving_verdict(cost, margin, 1000) == verdict


def test_a_matching_final_workbook_passes(final, workbook, inp, later):
    result = compare.compare(final)
    assert result.misses == []
    assert result.compared > compare.compare(workbook).compared + len(receipt.STEPS) * 20


def wrong_step(later):
    """TELUS's 2024 as restated in its 2025 report, against 2023 as printed the year before."""
    for line in ("revenue", "adjusted_ebitda"):
        later.facts[f"TELUS.{line}.FY2024.T_AR24"] = later.facts[f"TELUS.{line}.FY2024.T_AR25"]


@pytest.mark.parametrize("part, broken, missed, untouched", [
    (None, wrong_step, "Peers cost_growth TELUS", "Peers cost_growth BCE"),
    ("shaw_wireline", lambda later: {"revenue": 5461.0, "ebitda": 2534.0, "costs": 2927.0},
     "Receipt combined_costs_2022 BCE", "Receipt price"),
    ("wireless_forecast", lambda inp, m, year: dict.fromkeys(
        ("revenue", "ebitda", "operating_costs", "capex", "depreciation"), 0.0),
     "Forecast revenue without_wireless", "Forecast revenue forecast"),
    ("price_parts", lambda later: RIGHT_PARTS(later) | {"net_cash_paid": 16903.0 - 2155.0},
     "Receipt price BCE", "Receipt extra_profit"),
    ("average", lambda first, second: second, "Receipt cost_test Average", "Receipt cost_test TELUS"),
    # Nine months of depreciation taken for a year.
    ("new_depreciation", lambda later: 1053.0, "Receipt deal_return_new_depreciation BCE", "Receipt deal_return BCE"),
    # The depreciation Rogers leaves out of its adjusted figures, forgotten here too.
    ("left_out_depreciation", lambda later: 0.0, "Receipt deal_return_full_depreciation TELUS",
     "Receipt deal_return TELUS"),
    ("left_out_depreciation", lambda later: 0.0, "Receipt eps_adjusted_with_depreciation figure_2024",
     "Receipt eps_adjusted got"),
    # The lower return judged as kindly as the first.
    ("against_capital", lambda value, low, high: "inside the range", "Receipt full_return_against_capital Average",
     "Receipt return_against_capital Average"),
    # Interest on leases left in, which Rogers' own free cash flow leaves out.
    ("lease_interest", lambda inp, m: 0.0, "Forecast payout_free_cash_flow forecast",
     "Forecast payout_net_income"),
])
def test_a_final_workbook_that_breaks_a_rule_is_caught(tmp_path, inp, later, monkeypatch, part, broken, missed,
                                                       untouched):
    with monkeypatch.context() as patch:
        if part:
            patch.setattr(receipt, part, broken)
        else:
            broken(later)
        write_final(tmp_path / "wrong.xlsx", inp, later)
    misses = compare.compare(tmp_path / "wrong.xlsx").misses
    assert any(miss.startswith(missed) for miss in misses)
    assert not any(miss.startswith(untouched) for miss in misses)


@pytest.mark.parametrize("part, broken, problem", [
    ("price_parts", lambda later: RIGHT_PARTS(later) | {"net_cash_paid": 16903.0 - 2155.0}, "price against"),
    ("average", lambda first, second: second, "Peers cost_growth average")])
def test_receipt_checks_catch_it_too(inp, later, monkeypatch, part, broken, problem):
    monkeypatch.setattr(receipt, part, broken)
    sheets = receipt.receipt(inp, later)
    assert any(p.startswith(problem) for p in receipt.problems(later, sheets))
    assert sheets["Receipt"][receipt.LAST]["receipt_checks"] == 0


@pytest.mark.parametrize("sheet, row, column, value, miss", [
    ("Receipt", "payout", 5, lambda v: "met", "Receipt payout verdict"),
    ("Receipt", "eps_adjusted", ROGERS_ALONE, lambda v: None, "Receipt eps_adjusted rogers_alone"),
    ("Receipt", "eps_adjusted", ROGERS_ALONE, lambda v: 5.0, "Receipt eps_adjusted rogers_alone"),
    ("Receipt", "closing", 6, lambda v: None, "Receipt closing source"),
    ("Receipt", "payout", 4, lambda v: None, "Receipt payout got"),
    ("Receipt", "shaw_leases", 3, lambda v: -v, "Receipt shaw_leases"),
    ("Receipt", "saving_verdict", 3, lambda v: "visible in the accounts", "Receipt saving_verdict"),
    ("Receipt", "margin_test", 6, lambda v: 0, "Receipt margin_test No peers"),
    ("Receipt", "receipt_checks", 3, lambda v: 0, "Receipt receipt_checks"),
    ("Receipt", "deal_return", 0, lambda v: "", "Receipt deal_return BCE: missing row"),
    ("Forecast", "goodwill", 4, lambda v: 1, "Forecast goodwill without_wireless"),
    ("Forecast", "margin", 7, lambda v: v + 0.000002, "Forecast margin difference_share"),
    ("Results", "Rogers.revenue.FY2024.RCI_AR24", 2, lambda v: v + 1, "Results Rogers.revenue.FY2024.RCI_AR24"),
    ("Results", "control_total", 2, lambda v: v + 1, "Results control_total"),
])
def test_a_changed_final_cell_is_caught(final, sheet, row, column, value, miss):
    change(final, sheet, row, column, value)
    misses = compare.compare(final).misses
    assert misses and all(found.startswith(miss.split(":")[0].rsplit(" ", 1)[0]) for found in misses)
    assert any(found.startswith(miss) for found in misses)


def test_a_final_workbook_without_the_new_sheets_is_caught(tmp_path, inp):
    (tmp_path / "final").mkdir()
    write_workbook(tmp_path / "final" / "deal_receipt.xlsx", inp)
    assert compare.compare(tmp_path / "final" / "deal_receipt.xlsx").misses == [
        "Peers: missing sheet", "Forecast: missing sheet", "Receipt: missing sheet", "Results: missing sheet"]


@pytest.mark.skipif(not FINAL.exists(), reason="the final workbook hasn't been built yet")
def test_the_real_final_workbook_matches():
    result = compare.compare(FINAL)
    assert result.compared and result.misses == []
