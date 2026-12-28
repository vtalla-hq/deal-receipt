import subprocess
import sys

import openpyxl
import pytest

from checker import compare, recompute


@pytest.fixture
def inp():
    return recompute.Inputs()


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
    # 2022E and 2023E: 25% and 75% of $1,000m saved, 60% and 40% of $1,000m spent
    assert [m["ProForma"][y]["synergies"] for y in recompute.MERGED[:3]] == [250, 750, 1000]
    assert [m["ProForma"][y]["integration"] for y in recompute.MERGED[:3]] == [-600, -400, 0]


def test_a_year_late_moves_synergies_and_costs(inp):
    late = recompute.model(inp, 4)["ProForma"]
    assert [late[y]["synergies"] for y in recompute.MERGED[:4]] == [0, 250, 750, 1000]
    assert [late[y]["integration"] for y in recompute.MERGED[:4]] == [0, -600, -400, 0]


def test_needed_synergies_bring_net_value_to_zero(inp):
    needed = recompute.model(inp)["Returns"]["value"]["synergies_needed"]
    assert recompute.grid_net_value(inp, needed - 1000, 0) == pytest.approx(0, abs=1e-6)


def test_grids_at_rest_equal_the_base_case(inp):
    m = recompute.model(inp)
    assert recompute.grid_value_per_share(inp, 0, 0) == m["DCF"]["value"]["value_per_share"]
    assert recompute.grid_net_value(inp, 0, 0) == m["Returns"]["value"]["net_value"]
    assert recompute.grid_accretion_2024(inp, 0, 0) == m["Accretion"]["2024E"]["accretion"]
    assert recompute.grid_value_per_share(inp, 0.01, 0) < recompute.grid_value_per_share(inp, 0, 0.005)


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


# --- The comparison ---

def test_a_matching_workbook_passes(workbook):
    result = compare.compare(workbook)
    assert result.misses == []
    m = recompute.model(recompute.Inputs())
    cells = sum(len(values) for columns in m.values() for values in columns.values())
    assert result.compared == cells + 7 * 8 + 1


@pytest.mark.parametrize("sheet, row, column, value, caught", [
    ("Shaw", "working_assets", 5, lambda v: v + 0.002, True),
    ("Shaw", "working_assets", 5, lambda v: v + 0.0005, False),
    ("ProForma", "closing_equity", 6, lambda v: v + 0.002, True),
    ("Accretion", "accretion", 8, lambda v: v + 0.000002, True),
    ("Scenarios", 7, 7, lambda v: v + 0.002, True),
    ("Deal", "goodwill", 3, lambda v: "#REF!", True),
    ("Deal", "goodwill", 3, lambda v: None, True),
    ("Checks", "all_checks", 4, lambda v: 0, True),
])
def test_a_changed_cell_is_caught(workbook, sheet, row, column, value, caught):
    change(workbook, sheet, row, column, value)
    misses = compare.compare(workbook).misses
    assert len(misses) == caught
    assert all(miss.startswith(f"{sheet} {row}") for miss in misses)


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
    rows = {row for columns in recompute.model(inp).values() for values in columns.values() for row in values}
    assert compare.RATIOS <= rows | set(recompute.scenario_table(inp)[1])


@pytest.mark.skipif(not compare.WORKBOOK.exists(), reason="the announcement-day workbook hasn't been built yet")
def test_the_real_workbook_matches():
    result = compare.compare()
    assert result.compared and result.misses == []
