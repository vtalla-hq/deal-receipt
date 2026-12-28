"""Recompute the merger model from the three CSVs, straight from docs/CONTRACT.md.

Every section is {column: {row id: value}}. A column is a year such as "2024E", or "value" for a single value.
Costs, taxes, spending and dividends are negative; balances are positive. Money is CAD millions.
"""
import csv
import re
import statistics
import sys
from itertools import pairwise
from pathlib import Path

DATA = Path(__file__).resolve().parent.parent / "data"
HISTORY = {"2019A": "FY2019", "2020A": "FY2020"}
FORECAST = [f"{year}E" for year in range(2021, 2028)]
MERGED = FORECAST[1:]

ASSETS = ["cash", "working_assets", "fixed_assets", "intangibles", "investments", "other_assets", "goodwill"]
CLAIMS = ["debt", "leases", "working_liabilities", "other_liabilities", "deferred_tax", "equity"]
BALANCE = ASSETS + CLAIMS

DEBT = ["short_term_borrowings", "long_term_debt_current", "long_term_debt"]
LEASES = ["lease_liabilities_current", "lease_liabilities"]
GROUPS = {
    "Rogers": {
        "cash": ["cash"],
        "working_assets": ["accounts_receivable", "inventories", "contract_assets_current", "other_current_assets",
                           "derivatives_current_assets"],
        "fixed_assets": ["ppe"],
        "intangibles": ["intangibles"],
        "investments": ["investments"],
        "other_assets": ["derivatives_long_term_assets", "financing_receivables", "other_long_term_assets"],
        "goodwill": ["goodwill"],
        "debt": DEBT,
        "leases": LEASES,
        "working_liabilities": ["accounts_payable", "income_tax_payable", "other_current_liabilities",
                                "contract_liabilities_current"],
        "other_liabilities": ["provisions_long_term", "other_long_term_liabilities"],
        "deferred_tax": ["deferred_tax_liabilities"],
        "equity": ["total_equity"],
        "revenue": ["revenue"],
        "ebitda": ["adjusted_ebitda"],
        "depreciation": ["depreciation_amortization"],
        "restructuring": ["restructuring"],
        "interest": ["finance_costs"],
        "pretax": ["pretax_income"],
        "tax": ["income_tax"],
        "net_income": ["net_income"],
        "shares": ["weighted_shares_basic"],
    },
    "Shaw": {
        "cash": ["cash"],
        "working_assets": ["accounts_receivable", "inventories", "other_current_assets", "contract_assets_current"],
        "fixed_assets": ["ppe"],
        "intangibles": ["intangibles"],
        "investments": ["investments"],
        "other_assets": ["other_long_term_assets", "deferred_tax_assets", "contract_assets_long_term"],
        "goodwill": ["goodwill"],
        "debt": DEBT,
        "leases": LEASES,
        "working_liabilities": ["accounts_payable", "provisions_current", "income_tax_payable",
                                "contract_liabilities_current", "derivatives_current"],
        "other_liabilities": ["other_long_term_liabilities", "provisions_long_term", "deferred_credits",
                              "contract_liabilities_long_term"],
        "deferred_tax": ["deferred_tax_liabilities"],
        "equity": ["equity_shareholders", "non_controlling_interests"],
        "revenue": ["revenue"],
        "revenue_wireline": ["revenue_wireline"],
        "revenue_wireless": ["revenue_wireless"],
        "revenue_eliminations": ["revenue_eliminations"],
        "ebitda": ["adjusted_ebitda"],
        "ebitda_wireline": ["adjusted_ebitda_wireline"],
        "ebitda_wireless": ["adjusted_ebitda_wireless"],
        # The equipment lines sit between EBITDA and operating income, and shaw.depreciation_share includes them.
        "depreciation": ["depreciation_amortization", "amortization_equipment_revenue", "amortization_equipment_costs"],
        "restructuring": ["restructuring"],
        "interest": ["interest", "financing_cost_amortization"],
        "pretax": ["pretax_income"],
        "tax": ["current_tax", "deferred_tax"],
        "net_income": ["net_income"],
    },
}


class Inputs:
    def __init__(self, folder=DATA):
        def read(name):
            with open(Path(folder) / name, newline="", encoding="utf-8") as f:
                return list(csv.DictReader(f))

        self.facts, self.assumptions = {}, {}
        for row in read("facts_announcement.csv"):
            key = f"{row['entity']}.{row['line']}.{row['period']}"
            if key in self.facts:
                raise ValueError(f"two facts called {key}")
            self.facts[key] = float(row["value"])
        for row in read("assumptions.csv"):
            self.assumptions[row["id"], row["period"]] = row
        self.scenarios = {
            int(row["number"]): {k: v if k in ("name", "description") else float(v) for k, v in row.items()}
            for row in read("scenarios.csv")
        }

    def fact(self, key):
        return self.facts[key]

    def assumption(self, name, period="all"):
        row = self.assumptions.get((name, period)) or self.assumptions[name, "all"]
        if row["value"]:
            return float(row["value"])
        return self._total(row["numerator"]) / (self._total(row["denominator"]) if row["denominator"] else 1)

    def _total(self, expression):
        terms = re.findall(r"([+-]?)(\w+\.\w+\.\w+)", expression)
        if "".join(sign + key for sign, key in terms) != expression:
            raise ValueError(f"can't read {expression!r}")
        return sum((-1 if sign == "-" else 1) * self.facts[key] for sign, key in terms)


def add_totals(b):
    b["total_assets"] = sum(b[line] for line in ASSETS)
    b["total_liabilities_equity"] = sum(b[line] for line in CLAIMS)
    b["balance_check"] = b["total_assets"] - b["total_liabilities_equity"]


# --- One company standing alone ---------------------------------------------------------------------------------

def history(inp, company):
    years = {}
    for year, period in HISTORY.items():
        y = {row: sum(inp.fact(f"{company}.{line}.{period}") for line in lines)
             for row, lines in GROUPS[company].items()}
        y["other"] = y["pretax"] - y["ebitda"] - y["depreciation"] - y["restructuring"] - y["interest"]
        if "shares" in y:
            y["eps"] = y["net_income"] / y["shares"]
        add_totals(y)
        years[year] = y
    return years


def rogers_operations(inp, lever, prior, year):
    revenue = prior["revenue"] * (1 + inp.assumption("rogers.growth", year) + lever["growth_add"])
    margin = inp.assumption("rogers.margin", year) + lever["margin_add"]
    return {"revenue": revenue, "ebitda": revenue * margin, "shares": inp.fact("Rogers.weighted_shares_basic.FY2020")}


def shaw_operations(inp, lever, prior, year):
    y = {}
    for part in ("wireline", "wireless"):
        growth = inp.assumption(f"shaw.growth_{part}", year) + lever["growth_add"]
        margin = inp.assumption(f"shaw.margin_{part}", year) + lever["margin_add"]
        y[f"revenue_{part}"] = prior[f"revenue_{part}"] * (1 + growth)
        y[f"ebitda_{part}"] = y[f"revenue_{part}"] * margin
    share = inp.fact("Shaw.revenue_eliminations.FY2020") / inp.fact("Shaw.revenue.FY2020")
    segments = y["revenue_wireline"] + y["revenue_wireless"]
    y["revenue"] = segments / (1 - share)  # eliminations are a share of revenue after eliminations
    y["revenue_eliminations"] = y["revenue"] * share
    y["ebitda"] = y["ebitda_wireline"] + y["ebitda_wireless"]
    return y


def buybacks(inp):
    """An estimate of what Shaw paid for the shares it bought back between August 2020 and March 2021."""
    before = (inp.fact("Shaw.class_a_shares.FY2020") + inp.fact("Shaw.class_b_shares.FY2020")) / 1e6
    return (before - shaw_shares(inp)) * inp.assumption("shaw.buyback_price")


def standalone(inp, company, lever):
    def rate(name):
        return inp.assumption(f"{company.lower()}.{name}")

    if company == "Rogers":
        operations = rogers_operations
        dividends = rate("dividend_per_share") * inp.fact("Rogers.weighted_shares_basic.FY2020")
    else:
        operations = shaw_operations
        dividends = rate("dividend_per_share") * shaw_shares(inp) - inp.fact("Shaw.preferred_dividends.FY2020")

    years = history(inp, company)
    for before, year in pairwise(["2020A", *FORECAST]):
        prior = years[before]
        y = years[year] = operations(inp, lever, prior, year)
        y["depreciation"] = -rate("depreciation_share") * y["revenue"]
        y["restructuring"] = y["other"] = 0.0
        y["interest"] = -prior["debt"] * rate("debt_rate") - prior["leases"] * rate("lease_rate")
        y["pretax"] = y["ebitda"] + y["depreciation"] + y["interest"]
        y["tax"] = -inp.assumption("general.tax_rate") * y["pretax"]
        y["net_income"] = y["pretax"] + y["tax"]
        if "shares" in y:
            y["eps"] = y["net_income"] / y["shares"]

        for line in ("intangibles", "investments", "other_assets", "goodwill", "leases", "other_liabilities",
                     "deferred_tax"):
            y[line] = prior[line]
        for line in ("working_assets", "working_liabilities"):
            y[line] = prior[line] * y["revenue"] / prior["revenue"]
        y["change_working_capital"] = (prior["working_assets"] - prior["working_liabilities"]
                                       - y["working_assets"] + y["working_liabilities"])
        y["cfo"] = y["net_income"] - y["depreciation"] + y["change_working_capital"]
        y["capex"] = -rate("capex_share") * y["revenue"]
        y["lease_principal"] = -rate("lease_principal_share") * prior["leases"]
        y["dividends"] = -dividends
        if company == "Shaw":
            y["buybacks"] = -buybacks(inp) if year == "2021E" else 0.0
        bought_back = y.get("buybacks", 0.0)
        before_financing = (prior["cash"] + y["cfo"] + y["capex"] + y["lease_principal"] + y["dividends"]
                            + bought_back)
        y["debt_change"] = max(rate("minimum_cash") - before_financing, -prior["debt"])
        y["cash_change"] = before_financing + y["debt_change"] - prior["cash"]

        y["cash"] = prior["cash"] + y["cash_change"]
        new_leases = -y["lease_principal"]
        y["fixed_assets"] = prior["fixed_assets"] - y["capex"] + new_leases + y["depreciation"]
        y["debt"] = prior["debt"] + y["debt_change"]
        y["equity"] = prior["equity"] + y["net_income"] + y["dividends"] + bought_back
        add_totals(y)
    return years


# --- Shaw's shares and the claims ahead of them -----------------------------------------------------------------

def shaw_shares(inp):
    return (inp.fact("Shaw.class_a_shares.2021-03-12") + inp.fact("Shaw.class_b_shares.2021-03-12")) / 1e6


def options_cost(inp):
    gain = inp.fact("Deal.offer_price.2021-03-15") - inp.fact("Shaw.options_exercise_price.FY2020")
    return inp.fact("Shaw.options_outstanding.FY2020") / 1e6 * max(gain, 0.0)


def preferred_redemption(inp):
    shares = inp.fact("Shaw.preferred_shares_a.FY2020") + inp.fact("Shaw.preferred_shares_b.FY2020")
    return shares / 1e6 * inp.assumption("deal.preferred_redemption_price")


def net_debt_and_preferred(inp, b):
    return b["debt"] + b["leases"] + preferred_redemption(inp) - b["cash"]


def net_debt_at_announcement(inp, shaw):
    return net_debt_and_preferred(inp, shaw["2020A"]) + buybacks(inp)


def years_from_closing(year):
    return MERGED.index(year) + 0.5


def terminal_cash_flow(inp, last, growth):
    """2027's free cash flow if capital spending and new leases replace what wears out and let fixed assets grow."""
    keep = 1 - inp.assumption("general.tax_rate")
    # Divided by 1 + growth because the terminal value multiplies the whole flow by it.
    for_growth = growth * last["fixed_assets"] / (1 + growth)
    return (last["ebitda"] + last["depreciation"]) * keep + last["change_working_capital"] - for_growth


def growth_after_2027(inp, lever):
    return inp.assumption("dcf.terminal_growth") + lever["growth_add"]


def dcf(inp, lever, shaw, wacc_add=0.0, growth_add=0.0):
    t = inp.assumption("general.tax_rate")
    one = {}
    for bank, name, date in (("CIBC", "cibc", "2021-03-12"), ("TD", "td", "2021-03-13")):
        b = {line: inp.fact(f"{bank}.{line}.{date}") for line in (
            "risk_free_rate", "levered_beta", "equity_risk_premium", "size_premium", "debt_weight",
            "cost_of_debt_pretax", "tax_rate", "terminal_multiple_low", "terminal_multiple_high")}
        equity = b["risk_free_rate"] + b["levered_beta"] * b["equity_risk_premium"] + b["size_premium"]
        one[f"cost_of_equity_{name}"] = equity
        one[f"wacc_{name}"] = ((1 - b["debt_weight"]) * equity
                               + b["debt_weight"] * b["cost_of_debt_pretax"] * (1 - b["tax_rate"]))
        one[f"multiple_{name}"] = (b["terminal_multiple_low"] + b["terminal_multiple_high"]) / 2
    rate = one["wacc"] = (one["wacc_cibc"] + one["wacc_td"]) / 2 + lever["cost_of_capital_add"] + wacc_add
    growth = one["growth"] = growth_after_2027(inp, lever) + growth_add

    out = {"value": one}
    for year in FORECAST:
        y = shaw[year]
        out[year] = {"fcf": y["ebitda"] - t * (y["ebitda"] + y["depreciation"]) + y["capex"] + y["lease_principal"]
                     + y["change_working_capital"]}
    for year in MERGED:
        factor = (1 + rate) ** -years_from_closing(year)
        out[year] |= {"discount_factor": factor, "pv_fcf": out[year]["fcf"] * factor}
    pv = sum(out[year]["pv_fcf"] for year in MERGED)
    last = one["terminal_fcf"] = terminal_cash_flow(inp, shaw["2027E"], growth)

    one["pv_terminal_growth"] = last * (1 + growth) / (rate - growth) * (1 + rate) ** 0.5 / (1 + rate) ** 6
    one["ev_growth"] = pv + one["pv_terminal_growth"]
    multiple = (one.pop("multiple_cibc") + one.pop("multiple_td")) / 2
    terminal = multiple * shaw["2027E"]["ebitda"]
    one["pv_terminal_multiple"] = terminal / (1 + rate) ** 6
    one["ev_multiple"] = pv + one["pv_terminal_multiple"]
    # The growth that makes the growth method give the same terminal value, with the cash flow
    # paying for that growth. Found by halving, because the value only rises with growth.
    low, high = -0.5, rate - 1e-9
    for _ in range(100):
        g = (low + high) / 2
        value = terminal_cash_flow(inp, shaw["2027E"], g) * (1 + g) / (rate - g) * (1 + rate) ** 0.5
        low, high = (g, high) if value < terminal else (low, g)
    one["implied_growth"] = g

    one["net_debt_and_preferred"] = net_debt_and_preferred(inp, shaw["2021E"])
    one["equity_value"] = one["ev_growth"] - one["net_debt_and_preferred"]
    one["diluted_shares"] = shaw_shares(inp) + options_cost(inp) / inp.fact("Deal.offer_price.2021-03-15")
    one["value_per_share"] = one["equity_value"] / one["diluted_shares"]
    one["value_per_share_multiple"] = (one["ev_multiple"] - one["net_debt_and_preferred"]) / one["diluted_shares"]
    return out


# --- The deal ---------------------------------------------------------------------------------------------------

def deal_terms(inp, shaw):
    t = inp.assumption("general.tax_rate")
    offer = inp.fact("Deal.offer_price.2021-03-15")
    family_cash = inp.fact("Deal.family_cash_per_share.2021-03-13")
    family = inp.fact("Deal.family_shaw_shares.2021-03-12") / 1e6
    d = {
        "cash_to_shareholders": offer * (shaw_shares(inp) - family) + family_cash * family,
        "new_shares": inp.fact("Deal.family_rogers_shares.2021-03-13") / 1e6,
        "issue_price": (offer - family_cash) / inp.fact("Deal.family_exchange_ratio.2021-03-13"),
        "options_cost": options_cost(inp),
        "preferred_redemption": preferred_redemption(inp),
    }
    d["share_value"] = d["new_shares"] * d["issue_price"]
    d["equity_price"] = d["cash_to_shareholders"] + d["share_value"]
    d["fees"] = inp.assumption("deal.fees_share") * d["equity_price"]
    d["total_uses"] = (d["cash_to_shareholders"] + d["share_value"] + d["options_cost"] + d["preferred_redemption"]
                       + d["fees"])
    d["new_debt"] = d["cash_to_shareholders"] + d["options_cost"] + d["preferred_redemption"] + d["fees"]
    d["total_sources"] = d["share_value"] + d["new_debt"]

    d["purchase_price"] = d["equity_price"] + d["options_cost"]
    d["uplift"] = inp.assumption("deal.customer_relationships_share") * d["equity_price"]
    d["uplift_deferred_tax"] = t * d["uplift"]
    d["net_assets_acquired"] = (shaw["2021E"]["equity"] - d["preferred_redemption"] - shaw["2021E"]["goodwill"]
                                + d["uplift"] - d["uplift_deferred_tax"])
    d["goodwill"] = d["purchase_price"] - d["net_assets_acquired"]
    book = inp.fact("Shaw.long_term_debt_current.FY2020") + inp.fact("Shaw.long_term_debt.FY2020")
    d["goodwill_debt_at_fair_value"] = (
        d["goodwill"] + (inp.fact("Shaw.long_term_debt_fair_value.FY2020") - book) * (1 - t))
    d["ev_paid"] = d["equity_price"] + d["options_cost"] + net_debt_at_announcement(inp, shaw)
    d["ev_paid_closing"] = d["equity_price"] + d["options_cost"] + net_debt_and_preferred(inp, shaw["2021E"])
    return {"value": d}


def comps(inp, shaw, value, deal):
    multiples = [inp.fact(f"Precedent.{name}_ev_ebitda.{date}") for name, date in (
        ("dery", "2020-10-21"), ("mts", "2016-05-02"), ("bell_aliant", "2014-07-23"),
        ("mountain_cable", "2013-01-14"), ("bce_2007", "2007-06-30"))]
    ebitda = shaw["2020A"]["ebitda"]
    c = {"net_debt_at_announcement": net_debt_at_announcement(inp, shaw), "multiple_low": min(multiples), "multiple_median": statistics.median(multiples),
         "multiple_average": statistics.mean(multiples), "multiple_high": max(multiples),
         "ebitda_base": ebitda, "deal_multiple": deal["ev_paid"] / ebitda}
    for point in ("low", "median", "high"):
        equity = c[f"multiple_{point}"] * ebitda - c["net_debt_at_announcement"]
        c[f"value_per_share_{point}"] = equity / value["diluted_shares"]
    return {"value": c}


def synergy_shares(inp, lever, year):
    """Phase-in and integration timing for a year, both moved back by the scenario's delay."""
    since_closing = MERGED.index(year) + 1 - int(lever["synergy_delay_years"])
    phase = inp.assumption("synergy.phase_in", f"year{min(since_closing, 3)}") if since_closing > 0 else 0.0
    timing = inp.assumption("synergy.integration_timing", f"year{since_closing}") if since_closing in (1, 2) else 0.0
    return phase, timing * inp.assumption("synergy.integration_cost_multiple") * lever["integration_multiple"]


def leverage(inp, b, ebitda):
    derivatives = inp.fact("Rogers.net_debt_derivative_assets.FY2020")  # printed as a negative number
    return (b["debt"] + b["leases"] - b["cash"] + derivatives) / ebitda


def proforma(inp, lever, rogers, shaw, deal, run_rate, deal_rate):
    t = inp.assumption("general.tax_rate")
    r, s = rogers["2021E"], shaw["2021E"]
    adjustments = dict.fromkeys(BALANCE, 0.0) | {
        "intangibles": deal["uplift"],
        "goodwill": deal["goodwill"] - s["goodwill"],
        "debt": deal["new_debt"],
        "deferred_tax": deal["uplift_deferred_tax"],
        "equity": deal["share_value"] - deal["fees"] - s["equity"],
    }
    closing = {line: r[line] + s[line] + adjustments[line] for line in BALANCE}
    columns = {"Rogers": r, "Shaw": s, "Adjustments": adjustments, "Closing": closing}
    add_totals(adjustments)
    add_totals(closing)
    out = {name: {f"closing_{line}": column[line]
                  for line in [*BALANCE, "total_assets", "total_liabilities_equity", "balance_check"]}
           for name, column in columns.items()}
    r20, s20 = rogers["2020A"], shaw["2020A"]
    both = {line: r20[line] + s20[line] for line in ("debt", "leases", "cash", "ebitda")}
    both["debt"] += buybacks(inp) + deal["new_debt"]
    out["value"] = {"leverage_closing": leverage(inp, closing, r["ebitda"] + s["ebitda"]),
                    "leverage_2020": leverage(inp, both, both["ebitda"])}

    shares = r["shares"] + deal["new_shares"]
    minimum_cash = inp.assumption("rogers.minimum_cash") + inp.assumption("shaw.minimum_cash")
    amortization = deal["uplift"] / inp.assumption("deal.customer_relationships_life")
    prior = closing | {"debt_rogers": r["debt"], "debt_shaw": s["debt"], "debt_deal": deal["new_debt"]}
    for year in MERGED:
        r, s = rogers[year], shaw[year]
        y = out[year] = {line: r[line] + s[line] for line in (
            "revenue", "depreciation", "capex", "lease_principal", "change_working_capital", "working_assets",
            "working_liabilities", "leases")}
        phase, integration_share = synergy_shares(inp, lever, year)
        y["synergies"] = run_rate * phase
        y["integration"] = -run_rate * integration_share
        y["ebitda"] = r["ebitda"] + s["ebitda"] + y["synergies"]
        y["uplift_amortization"] = -amortization
        y["restructuring"] = y["other"] = 0.0
        y["interest"] = -(prior["debt_rogers"] * inp.assumption("rogers.debt_rate")
                          + prior["debt_shaw"] * inp.assumption("shaw.debt_rate")
                          + prior["debt_deal"] * deal_rate
                          + rogers[year]["leases"] * inp.assumption("rogers.lease_rate")
                          + shaw[year]["leases"] * inp.assumption("shaw.lease_rate"))  # leases are flat
        y["pretax"] = y["ebitda"] + y["depreciation"] + y["uplift_amortization"] + y["integration"] + y["interest"]
        y["tax"] = -t * y["pretax"]  # includes the deferred tax that unwinds with the uplift
        y["net_income"] = y["pretax"] + y["tax"]
        y["shares"] = shares
        y["eps"] = y["net_income"] / shares

        unwind = t * amortization
        y["cfo"] = y["net_income"] - y["depreciation"] + amortization - unwind + y["change_working_capital"]
        y["dividends"] = -inp.assumption("rogers.dividend_per_share") * shares
        before_financing = prior["cash"] + y["cfo"] + y["capex"] + y["lease_principal"] + y["dividends"]
        spare = before_financing - minimum_cash  # negative is a shortfall, drawn as deal debt
        deal_change = -min(spare, prior["debt_deal"])
        rogers_change = -min(max(spare + deal_change, 0.0), prior["debt_rogers"])
        y["debt_deal"] = prior["debt_deal"] + deal_change
        y["debt_rogers"] = prior["debt_rogers"] + rogers_change
        y["debt_shaw"] = prior["debt_shaw"]
        y["debt_change"] = deal_change + rogers_change
        y["cash_change"] = before_financing + y["debt_change"] - prior["cash"]

        y["cash"] = prior["cash"] + y["cash_change"]
        y["fixed_assets"] = prior["fixed_assets"] - y["capex"] - y["lease_principal"] + y["depreciation"]
        y["intangibles"] = prior["intangibles"] - amortization
        for line in ("investments", "other_assets", "goodwill", "other_liabilities"):
            y[line] = prior[line]
        y["debt"] = y["debt_rogers"] + y["debt_shaw"] + y["debt_deal"]
        y["deferred_tax"] = prior["deferred_tax"] - unwind
        y["equity"] = prior["equity"] + y["net_income"] + y["dividends"]
        add_totals(y)
        y["leverage"] = leverage(inp, y, y["ebitda"])
        y["payout"] = -y["dividends"] / y["net_income"]
        prior = y
    return out


def accretion(inp, rogers, merged, deal_rate):
    keep = 1 - inp.assumption("general.tax_rate")
    out = {}
    brought_in = 0.0  # after-tax cash from synergies so far, with the deal debt interest it saved
    for year in MERGED:
        y = merged[year]
        this_year = (y["synergies"] + y["integration"]) * keep
        interest_saved = brought_in * deal_rate * keep
        brought_in += this_year + interest_saved
        alone, eps = rogers[year]["eps"], y["eps"]
        cash = (y["net_income"] - (y["uplift_amortization"] + y["integration"]) * keep) / y["shares"]
        without = (y["net_income"] - this_year - interest_saved) / y["shares"]
        out[year] = {"eps_alone": alone, "eps_merged": eps, "accretion": eps / alone - 1,
                     "eps_cash_merged": cash, "accretion_cash": cash / alone - 1,
                     "eps_no_synergies": without, "accretion_no_synergies": without / alone - 1}
    return out


def break_even(worth_less_price, value_integration, savings_per_dollar):
    """The run-rate that brings net value to 0 while the integration bill stays what the scenario says."""
    return -(worth_less_price + value_integration) / savings_per_dollar


def returns(inp, lever, shaw, value, deal, merged, run_rate):
    keep = 1 - inp.assumption("general.tax_rate")
    rate = value["value"]["wacc"]
    # What each $1 of run-rate saves and costs. The perpetuity's flows also fall mid-year, so 2027's factor carries it.
    savings = value[MERGED[-1]]["discount_factor"] * keep / rate
    bill = 0.0
    for year in MERGED:
        phase, integration_share = synergy_shares(inp, lever, year)
        savings += phase * keep * value[year]["discount_factor"]
        bill -= integration_share * keep * value[year]["discount_factor"]
    paid = deal["ev_paid_closing"] + deal["fees"]
    one = {"value_savings": run_rate * savings, "value_integration": run_rate * bill,
           "shaw_value": value["value"]["ev_growth"]}
    one["value_synergies"] = one["value_savings"] + one["value_integration"]
    for suffix, worth in (("", one["shaw_value"]), ("_multiple", value["value"]["ev_multiple"])):
        one[f"net_value{suffix}"] = worth + one["value_synergies"] - paid
        one[f"synergies_needed{suffix}"] = break_even(worth - paid, one["value_integration"], savings)
    promised = sum(inp.fact(f"Deal.promise_{part}.2021-03-15")
                   for part in ("5g_investment", "rural_fund", "extra_investment"))
    years = int(inp.assumption("deal.extra_investment_years"))
    one["extra_investment_cost"] = sum(promised / years * value[year]["discount_factor"] for year in MERGED[:years])
    out = {"value": one}
    invested = paid
    for year in MERGED:
        invested -= merged[year]["integration"]
        nopat = (shaw[year]["ebitda"] + shaw[year]["depreciation"] + merged[year]["synergies"]) * keep
        out[year] = {"nopat": nopat, "invested_capital": invested, "return_on_deal": nopat / invested,
                     "cost_of_capital": rate}
    return out


# --- Everything -------------------------------------------------------------------------------------------------

def model(inp, scenario=1, *, wacc_add=0.0, growth_add=0.0, synergy_add=0.0, debt_rate_add=0.0, **levers):
    """All sheets for one scenario. The four adders are the ones on Sensitivity: growth is growth after 2027 only,
    and synergies are CAD millions a year. Any scenario lever can be replaced by name."""
    lever = inp.scenarios[scenario] | levers
    run_rate = inp.assumption("synergy.run_rate") * lever["synergy_multiple"] + synergy_add
    deal_rate = inp.assumption("deal.debt_rate") + lever["deal_debt_rate_add"] + debt_rate_add
    rogers, shaw = standalone(inp, "Rogers", lever), standalone(inp, "Shaw", lever)
    value = dcf(inp, lever, shaw, wacc_add, growth_add)
    deal = deal_terms(inp, shaw)
    merged = proforma(inp, lever, rogers, shaw, deal["value"], run_rate, deal_rate)
    return {
        "Rogers": rogers, "Shaw": shaw, "DCF": value, "Comps": comps(inp, shaw, value["value"], deal["value"]),
        "Deal": deal, "ProForma": merged, "Accretion": accretion(inp, rogers, merged, deal_rate),
        "Returns": returns(inp, lever, shaw, value, deal["value"], merged, run_rate),
    }


def largest_balance_error(m):
    return max(abs(value) for sheet in ("Rogers", "Shaw", "ProForma") for column in m[sheet].values()
               for row, value in column.items() if row.endswith("balance_check"))


def scenario_table(inp):
    table = {}
    for number in inp.scenarios:
        m = model(inp, number)
        table[number] = {f"accretion_{year}": m["Accretion"][year]["accretion"] for year in MERGED[:3]} | {
            "leverage_closing": m["ProForma"]["value"]["leverage_closing"],
            "leverage_2024E": m["ProForma"]["2024E"]["leverage"],
            "net_value": m["Returns"]["value"]["net_value"],
            "net_value_multiple": m["Returns"]["value"]["net_value_multiple"],
            "return_2024E": m["Returns"]["2024E"]["return_on_deal"],
            "cost_of_capital": m["DCF"]["value"]["wacc"],
            "largest_balance_error": largest_balance_error(m),
        }
    return table


# The three grids on Sensitivity: the two adders each moves, and the figure it shows.
GRIDS = {
    frozenset({"wacc_add", "growth_add"}): lambda m: ("value_per_share", m["DCF"]["value"]["value_per_share"]),
    frozenset({"synergy_add", "wacc_add"}): lambda m: ("net_value", m["Returns"]["value"]["net_value"]),
    frozenset({"synergy_add", "debt_rate_add"}): lambda m: ("accretion", m["Accretion"]["2024E"]["accretion"]),
}


def grid(inp, **adders):
    return GRIDS[frozenset(adders)](model(inp, **adders))


def base_levels(inp):
    """What each adder is added to in the base case, so a grid's printed level can be turned back into an adder."""
    one = model(inp)["DCF"]["value"]
    return {"wacc_add": one["wacc"], "growth_add": one["growth"], "synergy_add": inp.assumption("synergy.run_rate"),
            "debt_rate_add": inp.assumption("deal.debt_rate")}


def cost_of_capital_table(inp):
    base = base_levels(inp)["wacc_add"]
    low, high = (inp.fact(f"CIBC.wacc_{end}.2021-03-12") for end in ("low", "high"))
    names = ("net_value", "net_value_multiple", "synergies_needed", "synergies_needed_multiple")
    table = {}
    for rate in (low, base, high):
        one = model(inp, wacc_add=rate - base)["Returns"]["value"]
        table[rate] = {name: one[name] for name in names}
    return table


def debt_rate_table(inp):
    base = base_levels(inp)["debt_rate_add"]
    table = {}
    for rate in (base, inp.fact("Rogers.average_borrowing_rate.FY2020")):
        year = model(inp, debt_rate_add=rate - base)["Accretion"]["2024E"]
        table[rate] = {name: year[name] for name in ("accretion", "accretion_no_synergies")}
    return table


def problems(inp):
    """Every rule the recomputation breaks, over all scenarios. Empty when it holds together."""
    found = []

    def same(what, a, b, tolerance=0.001):
        if not abs(a - b) <= tolerance:
            found.append(f"{what}: {a:.6f} against {b:.6f}")

    for number in inp.scenarios:
        m = model(inp, number)
        for sheet in ("Rogers", "Shaw", "ProForma"):
            for column, rows in m[sheet].items():
                for row in ("balance_check", "closing_balance_check"):
                    if row in rows:
                        same(f"scenario {number} {sheet} {column} balance sheet", rows[row], 0)
        for sheet, years in (("Rogers", ["2020A", *FORECAST]), ("Shaw", ["2020A", *FORECAST]), ("ProForma", MERGED)):
            for before, year in pairwise(years):
                y = m[sheet][year]
                moved = sum(y.get(line, 0.0) for line in (
                    "cfo", "capex", "lease_principal", "dividends", "buybacks", "debt_change"))
                same(f"scenario {number} {sheet} {year} cash", y["cash"], m[sheet][before]["cash"] + moved)
        d = m["Deal"]["value"]
        same(f"scenario {number} sources and uses", d["total_sources"], d["total_uses"])
        one = m["DCF"]["value"]
        if one["wacc"] - one["growth"] < inp.assumption("check.rate_growth_gap"):
            found.append(f"scenario {number} cost of capital {one['wacc']:.4f} is too close to growth {one['growth']:.4f}")
        without = model(inp, number, synergy_multiple=0.0)
        for year in MERGED:
            same(f"scenario {number} {year} no-synergy path", m["Accretion"][year]["eps_no_synergies"],
                 without["Accretion"][year]["eps_merged"])

    base = model(inp)
    same("ev_paid as announced", base["Deal"]["value"]["ev_paid"],
         inp.fact("Deal.transaction_value_approx.2021-03-15"), inp.assumption("check.transaction_value_tolerance"))
    for company in ("Rogers", "Shaw"):
        for year, period in HISTORY.items():
            y = base[company][year]
            same(f"{company} {year} assets", y["total_assets"], inp.fact(f"{company}.total_assets.{period}"))
            same(f"{company} {year} liabilities and equity", y["total_liabilities_equity"],
                 inp.fact(f"{company}.total_liabilities_and_equity.{period}"))
            same(f"{company} {year} net income", y["pretax"] + y["tax"], y["net_income"])
    y = base["Rogers"]["2020A"]
    same("Rogers 2020 leverage as printed", round(leverage(inp, y, y["ebitda"]), 1),
         inp.fact("Rogers.debt_leverage_ratio.FY2020"))
    return found


def main():
    inp = Inputs()
    m = model(inp, int(sys.argv[1]) if len(sys.argv) > 1 else 1)
    for sheet, columns in m.items():
        for column, rows in columns.items():
            print(sheet, column, " ".join(f"{row}={value:.6g}" for row, value in rows.items()))
    for number, row in scenario_table(inp).items():
        print("Scenario", number, " ".join(f"{name}={value:.6g}" for name, value in row.items()))
    for table in (cost_of_capital_table(inp), debt_rate_table(inp)):
        for rate, row in table.items():
            print(f"At {rate:.4%}", " ".join(f"{name}={value:.6g}" for name, value in row.items()))
    found = problems(inp)
    print("\n".join(found) or "no broken rules in any scenario")
    return 1 if found else 0


if __name__ == "__main__":
    sys.exit(main())
