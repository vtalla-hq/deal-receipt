"""Recompute the final sheets (Peers, Forecast, Receipt) from the CSVs, straight from docs/CONTRACT.md, "The receipt".

A sheet is {column: {row id: value}}, as in recompute.py. Two columns aren't printed headers: FIRST is the first
column of figures and LAST the last number in the row. A value of None must be blank in the workbook, and WORDS must
hold something.
"""
import csv
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from checker import recompute

FIRST, LAST, WORDS = "first column", "last number", "any words"
YEARS = {"FY2022": "RCI_AR23", "FY2023": "RCI_AR23", "FY2024": "RCI_AR24", "FY2025": "RCI_AR25"}
STEPS = {"BCE": [("FY2022", "FY2023", "BCE_AR23"), ("FY2023", "FY2024", "BCE_AR24")],
         "TELUS": [("FY2022", "FY2023", "T_AR23"), ("FY2023", "FY2024", "T_AR24")]}
PURCHASE = "2023-04-03.RCI_AR23"

MET, NOT_MET = "met", "not met"
COMPANY_SAYS = "company says met, filings can't confirm"
OWN_MEASURE = "met, on Rogers' own measure only"
WOULD, WOULD_NOT = "would be met (added later)", "would not be met (added later)"


class Later:
    def __init__(self, folder=recompute.DATA):
        self.facts = {}
        with open(Path(folder) / "facts_later.csv", newline="", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                key = f"{row['entity']}.{row['line']}.{row['period']}.{row['doc_id']}"
                if key in self.facts:
                    raise ValueError(f"two later facts called {key}")
                self.facts[key] = float(row["value"])

    def fact(self, key):
        return self.facts[key]

    def rogers(self, line, year):
        return self.fact(f"Rogers.{line}.{year}.{YEARS[year]}")

    def purchase(self, line):
        return self.fact(f"Shaw.{line}.{PURCHASE}")


def average(first, second):
    return (first + second) / 2


def by_peer(figure):
    """The same figure for each peer, and the mean of the two."""
    both = {peer: figure(peer) for peer in STEPS}
    return both | {"Average": average(*both.values())}


def as_columns(rows):
    out = {}
    for row, values in rows.items():
        for column, value in values.items():
            out.setdefault(column, {})[row] = value
    return out


# --- The peers --------------------------------------------------------------------------------------------------

def peer_rows(later):
    def telecom(peer, year, doc):
        revenue = later.fact(f"{peer}.revenue.{year}.{doc}")
        ebitda = later.fact(f"{peer}.adjusted_ebitda.{year}.{doc}")
        costs = -later.fact(f"{peer}.operating_costs.{year}.{doc}") if peer == "BCE" else revenue - ebitda
        return {"costs": costs, "ebitda": ebitda, "margin": ebitda / revenue}

    def growth(peer, line):
        total = 1.0
        for before, after, doc in STEPS[peer]:
            total *= telecom(peer, after, doc)[line] / telecom(peer, before, doc)[line]
        return total - 1

    def margin_change(peer):
        return sum(telecom(peer, after, doc)["margin"] - telecom(peer, before, doc)["margin"]
                   for before, after, doc in STEPS[peer])

    return {"cost_growth": by_peer(lambda peer: growth(peer, "costs")),
            "ebitda_growth": by_peer(lambda peer: growth(peer, "ebitda")), "margin_change": by_peer(margin_change)}


# --- Forecast against actual ------------------------------------------------------------------------------------

def capital(equity, borrowings, leases, cash):
    return equity + borrowings + leases - cash


def actual_year(inp, later, year):
    def total(*lines):
        return sum(later.rogers(line, year) for line in lines)

    revenue, ebitda = total("revenue"), total("adjusted_ebitda")
    depreciation = -total("depreciation_amortization")
    cash = total("cash") + (total("restricted_cash") if year == "FY2022" else 0.0)
    invested = capital(total("total_equity"), total(*recompute.DEBT), total(*recompute.LEASES), cash)
    return {
        "revenue": revenue, "operating_costs": -total("operating_costs"), "ebitda": ebitda,
        "margin": ebitda / revenue, "capex": -total("capital_expenditures"), "depreciation": depreciation,
        "finance_costs": -total("finance_costs"), "net_income": total("net_income"), "eps": total("eps_basic"),
        "eps_adjusted": total("adjusted_eps_basic"),
        "cash_flow_per_share": total("operating_cash_flow") / total("weighted_shares_basic"),
        "leverage": total("debt_leverage_ratio"), "payout_net_income": total("payout_net_income"),
        "payout_free_cash_flow": total("payout_free_cash_flow"),
        "return_on_capital": (ebitda - depreciation) * (1 - inp.assumption("general.tax_rate")) / invested,
        "borrowing_rate": total("average_borrowing_rate"),
    }


def lease_interest(inp, m):
    return sum(m[company]["2021E"]["leases"] * inp.assumption(f"{company.lower()}.lease_rate")
               for company in ("Rogers", "Shaw"))  # leases are flat


def forecast_free_cash_flow(inp, m, year):
    """Free cash flow as Rogers prints it, since the actual ratio beside it is Rogers' own: adjusted EBITDA less
    capital spending, interest on borrowings (not leases) and cash taxes. The model earns no interest on cash."""
    y = m["ProForma"][year]
    borrowing_interest = -y["interest"] - lease_interest(inp, m)
    cash_tax = -y["tax"] - inp.assumption("general.tax_rate") * y["uplift_amortization"]
    return y["ebitda"] + y["capex"] - borrowing_interest - cash_tax


def wireless_forecast(inp, m, year):
    y = m["Shaw"][year]
    revenue = y["revenue_wireless"]
    return {"revenue": revenue, "ebitda": y["ebitda_wireless"], "operating_costs": revenue - y["ebitda_wireless"],
            "capex": inp.assumption("shaw.capex_share") * revenue,
            "depreciation": inp.assumption("shaw.depreciation_share") * revenue}


def forecast_rows(inp, later, m, year="2024E", against="FY2024"):
    y = m["ProForma"][year]
    depreciation = -y["depreciation"] - y["uplift_amortization"]
    invested = capital(y["equity"], y["debt"], y["leases"], y["cash"])
    forecast = {
        "revenue": y["revenue"], "operating_costs": y["revenue"] - y["ebitda"], "ebitda": y["ebitda"],
        "margin": y["ebitda"] / y["revenue"], "capex": -y["capex"], "depreciation": depreciation,
        "finance_costs": -y["interest"], "net_income": y["net_income"], "eps": y["eps"], "leverage": y["leverage"],
        "payout_net_income": y["payout"],
        "payout_free_cash_flow": -y["dividends"] / forecast_free_cash_flow(inp, m, year),
        "return_on_capital": (y["ebitda"] - depreciation) * (1 - inp.assumption("general.tax_rate")) / invested,
        "goodwill": m["Deal"]["value"]["goodwill"],
    }
    out = wireless_forecast(inp, m, year)
    without = {row: forecast[row] - out[row] for row in out}
    without["margin"] = without["ebitda"] / without["revenue"]
    actual = actual_year(inp, later, against) | {"goodwill": later.purchase("goodwill")}
    rows = {}
    for row, value in forecast.items():
        base = without.get(row, value)
        difference = actual[row] - base
        rows[row] = {"forecast": value, "without_wireless": without.get(row), "actual": actual[row],
                     "difference": difference, "difference_share": difference / base}
    return rows


def yearly_rows(inp, later):
    names = ("revenue", "ebitda", "margin", "eps", "eps_adjusted", "cash_flow_per_share", "leverage",
             "return_on_capital", "borrowing_rate")
    actual = {year: actual_year(inp, later, year) for year in YEARS}
    return {f"actual_{name}": {year: actual[year][name] for year in YEARS} for name in names}


# --- The receipt ------------------------------------------------------------------------------------------------

def promise_rows(inp, later, m):
    before, after = actual_year(inp, later, "FY2022"), actual_year(inp, later, "FY2024")

    def rise(name):
        change = after[name] / before[name] - 1
        return {"promised": WORDS, "got": change, "verdict": MET if change > 0 else NOT_MET}

    eps_alone = m["Accretion"]["2024E"]["eps_alone"]
    rogers_2024 = m["Rogers"]["2024E"]

    def accretion(name, alone=eps_alone, met=MET):
        """A figure per share has to beat both 2022 and what the frozen model gave Rogers alone."""
        row = rise(name)
        return row | {"rogers_alone": alone, "verdict": met if row["got"] > 0 and after[name] > alone else NOT_MET}

    def promise(line):
        return inp.fact(f"Deal.{line}.2021-03-15")

    synergies = later.fact("Rogers.synergies_reported.2024-03-31.RCI_Q124")
    leverage = later.fact("Rogers.pro_forma_leverage_ratio.2023-06-30.RCI_Q223")
    # Both ratios have to be below 30%, so the higher one decides.
    payout = max(after["payout_net_income"], after["payout_free_cash_flow"])
    agencies = later.rogers("investment_grade_agencies", "FY2024")
    kept = agencies >= later.rogers("investment_grade_agencies", "FY2023") > 0
    closing = later.fact("Deal.closing_date.2023-04-03.RCI_AR23")
    # Rogers leaves this depreciation out of its adjusted figure. Put back after tax, as an extra view.
    put_back = left_out_depreciation(later) * (1 - inp.assumption("general.tax_rate"))
    with_depreciation = after["eps_adjusted"] - put_back / later.rogers("weighted_shares_basic", "FY2024")
    rows = {
        "synergies": {"promised": promise("promise_synergies"), "got": synergies,
                      "verdict": COMPANY_SAYS if synergies >= promise("promise_synergies") else NOT_MET},
        "eps_reported": accretion("eps"),
        "eps_adjusted": accretion("eps_adjusted", met=OWN_MEASURE),
        "eps_adjusted_with_depreciation": {
            "promised": WORDS, "got": with_depreciation / before["eps_adjusted"] - 1,
            "verdict": WOULD if with_depreciation > max(before["eps_adjusted"], eps_alone) else WOULD_NOT,
            "rogers_alone": eps_alone, "figure_2024": with_depreciation},
        "cash_flow_per_share": accretion("cash_flow_per_share", alone=rogers_2024["cfo"] / rogers_2024["shares"]),
        "leverage": {"promised": promise("promise_leverage_at_close"), "got": leverage,
                     "verdict": MET if leverage < promise("promise_leverage_at_close") + 0.5 else NOT_MET},
        "payout": {"promised": promise("promise_payout_ratio"), "got": WORDS,
                   "verdict": MET if payout < promise("promise_payout_ratio") else NOT_MET},
        "rating": {"promised": WORDS, "got": agencies, "verdict": MET if kept else NOT_MET},
        "closing": {"promised": WORDS, "got": "April 3, 2023" if closing == 2023.25 else str(closing),
                    "verdict": MET if closing <= promise("expected_close_latest") else NOT_MET},
    }
    return {row: values | {"source": WORDS} for row, values in rows.items()}


def shaw_wireline(later):
    revenue = later.fact("Shaw.revenue_wireline.FY2022.SHAW_AR22")
    ebitda = later.fact("Shaw.adjusted_ebitda_wireline.FY2022.SHAW_AR22")
    return {"revenue": revenue, "ebitda": ebitda, "costs": revenue - ebitda}


def saving_verdict(cost_test, margin_test, promised):
    lower = min(cost_test, margin_test)
    return "visible in the accounts" if lower >= promised else "partly visible" if lower > 0 else "not visible"


def against_capital(value, low, high):
    return "above" if value > high else "below" if value < low else "inside the range"


def cost_test(costs_2022, growth, costs_2024):
    return {peer: costs_2022 * (1 + growth[peer]) - costs_2024 for peer in growth}


def margin_test(before, change, after):
    """Points of margin gained beyond the peers, on 2024 revenue. Both sides are {revenue, ebitda}."""
    gained = after["ebitda"] / after["revenue"] - before["ebitda"] / before["revenue"]
    return {peer: (gained - change[peer]) * after["revenue"] for peer in change}


def price_parts(later):
    return {
        "net_cash_paid": later.purchase("net_cash_paid"),  # already less the Freedom Mobile proceeds
        "share_consideration": later.purchase("share_consideration"),
        "shaw_borrowings": -sum(later.purchase(line) for line in recompute.DEBT),
        "shaw_leases": -sum(later.purchase(line) for line in recompute.LEASES),
        "shaw_costs": -later.fact("Rogers.shaw_costs.FY2021.RCI_AR22") - sum(
            later.rogers("shaw_costs", year) for year in ("FY2022", "FY2023", "FY2024")),
    }


def new_depreciation(later):
    """A year of depreciation on Shaw's property at its value on the closing date, from the nine months printed."""
    return -later.purchase("depreciation_since_closing_2023") * 12 / 9


def left_out_depreciation(later):
    """2024 depreciation and amortization on the extra value Rogers gave Shaw's assets."""
    return -later.rogers("shaw_fair_value_depreciation", "FY2024")


def money_rows(inp, later, m, peers):
    """Did the saving show up, was the price earned back, and the views added later."""
    def rogers(year, part=""):
        return {"revenue": later.rogers(f"revenue{part}", year), "ebitda": later.rogers(f"adjusted_ebitda{part}", year),
                "costs": -later.rogers(f"operating_costs{part}", year)}

    def plus_shaw(year_2022):
        return {line: year_2022[line] + wireline[line] for line in wireline}

    wireline = shaw_wireline(later)
    before, after = plus_shaw(rogers("FY2022")), rogers("FY2024")
    peer_costs, peer_margin = peers["cost_growth"], peers["margin_change"]
    everywhere = [*peers["cost_growth"], "No peers"]
    rows = {
        "combined_costs_2022": dict.fromkeys(everywhere, before["costs"]),
        "cost_test": cost_test(before["costs"], peer_costs | {"No peers": 0.0}, after["costs"]),
        "margin_test": margin_test(before, peer_margin, after) | {"No peers": None},
    }
    promised = inp.fact("Deal.promise_synergies.2021-03-15")
    rows["saving_verdict"] = {
        column: saving_verdict(rows["cost_test"][column], rows["margin_test"][column], promised) for column in peer_costs}

    keep = 1 - inp.assumption("general.tax_rate")
    segments = wireline["revenue"] + later.fact("Shaw.revenue_wireless.FY2022.SHAW_AR22")
    depreciation = -later.fact("Shaw.depreciation_amortization.FY2022.SHAW_AR22") * wireline["revenue"] / segments
    parts = price_parts(later)
    price = sum(parts.values())
    alone = {peer: later.rogers("adjusted_ebitda", "FY2022") * (1 + growth)
             for peer, growth in peers["ebitda_growth"].items()}
    extra = {peer: after["ebitda"] - alone[peer] for peer in alone}
    profit = {peer: (extra[peer] - depreciation) * keep for peer in alone}
    outage = later.fact("Rogers.outage_credits.FY2022.RCI_AR23")
    consent_fees = -later.fact("Rogers.consent_fees.FY2023.RCI_AR23")
    rows |= {
        "rogers_alone_ebitda": alone, "extra_ebitda": extra, "shaw_depreciation": dict.fromkeys(alone, depreciation),
        "extra_profit": profit, "price": dict.fromkeys(alone, price),
        "deal_return": {peer: profit[peer] / price for peer in alone},
        "deal_return_full_depreciation": {
            peer: (extra[peer] - depreciation - left_out_depreciation(later)) * keep / price for peer in alone},
        "deal_return_outage": {
            peer: (extra[peer] - outage * (1 + growth) - depreciation) * keep / price
            for peer, growth in peers["ebitda_growth"].items()},
        "deal_return_consent_fees": {peer: profit[peer] / (price + consent_fees) for peer in alone},
        "deal_return_new_depreciation": {
            peer: (extra[peer] - new_depreciation(later)) * keep / price for peer in alone},
    }
    low, high = inp.fact("CIBC.wacc_low.2021-03-12"), inp.fact("CIBC.wacc_high.2021-03-12")
    for name, judged in (("return_against_capital", "deal_return"),
                         ("full_return_against_capital", "deal_return_full_depreciation")):
        rows[name] = {column: against_capital(value, low, high) for column, value in rows[judged].items()}
    beside = parts | {
        "cost_of_capital_low": low,
        "cost_of_capital_high": high,
        "model_return_on_deal": m["Returns"]["2024E"]["return_on_deal"],
        "borrowing_rate_2024": later.rogers("average_borrowing_rate", "FY2024"),
    }
    rows |= {name: {FIRST: value} for name, value in beside.items()}

    cable_before, cable_after = plus_shaw(rogers("FY2022", "_cable")), rogers("FY2024", "_cable")
    with_credits = {"revenue": before["revenue"] + outage, "ebitda": before["ebitda"] + outage}
    media = (later.fact("Rogers.adjusted_ebitda_media.FY2025.RCI_AR25")
             - later.fact("Rogers.adjusted_ebitda_media.FY2024.RCI_AR25"))
    ebitda_2025 = later.rogers("adjusted_ebitda", "FY2025") - media
    price_2025 = price - later.rogers("shaw_costs", "FY2025")
    return rows | {
        "cable_cost_test": cost_test(cable_before["costs"], peer_costs, cable_after["costs"]),
        "cable_margin_test": margin_test(cable_before, peer_margin, cable_after),
        "margin_test_outage": margin_test(with_credits, peer_margin, after),
        "deal_return_2025": {peer: (ebitda_2025 - alone[peer] - depreciation) * keep / price_2025 for peer in alone},
    }


# --- Everything -------------------------------------------------------------------------------------------------

def receipt(inp, later):
    peers, m = peer_rows(later), recompute.model(inp)
    forecast = forecast_rows(inp, later, m) | yearly_rows(inp, later)
    money = promise_rows(inp, later, m) | money_rows(inp, later, m, peers)
    sheets = {"Peers": as_columns(peers), "Forecast": as_columns(forecast), "Receipt": as_columns(money)}
    sheets["Receipt"][LAST] = {"receipt_checks": int(not problems(later, sheets))}
    return sheets


def problems(later, sheets):
    """The contract's receipt_checks, worked out from the recomputed sheets. The live scenario is always 1 here."""
    found = []

    def same(what, a, b, tolerance):
        if not abs(a - b) <= tolerance:
            found.append(f"{what}: {a:.6f} against {b:.6f}")

    for name in ("Peers", "Receipt"):
        for row, value in sheets[name]["Average"].items():
            if isinstance(value, str):
                continue
            same(f"{name} {row} average", value, (sheets[name]["BCE"][row] + sheets[name]["TELUS"][row]) / 2, 1e-6)
    note = (later.purchase("cash_consideration") + later.purchase("share_consideration")
            - sum(later.purchase(line) for line in [*recompute.DEBT, *recompute.LEASES, "bank_advances"])
            - later.purchase("freedom_proceeds") - later.fact("Rogers.shaw_costs.FY2021.RCI_AR22")
            - sum(later.rogers("shaw_costs", year) for year in ("FY2022", "FY2023", "FY2024")))
    same("price against the purchase note", sheets["Receipt"]["Average"]["price"], note, 0.001)
    for year in YEARS:
        same(f"{year} adjusted EBITDA", later.rogers("adjusted_ebitda", year),
             later.rogers("revenue", year) + later.rogers("operating_costs", year), 0.001)
    return found


def main():
    inp, later = recompute.Inputs(), Later()
    sheets = receipt(inp, later)
    for sheet, columns in sheets.items():
        rows = dict.fromkeys(row for values in columns.values() for row in values)
        for row in rows:
            shown = {column: values[row] for column, values in columns.items() if row in values}
            print(sheet, row, " ".join(f"{column}={value:.6g}" if isinstance(value, float | int) else
                                       f"{column}={value}" for column, value in shown.items()))
    found = problems(later, sheets)
    print("\n".join(found) or "receipt checks pass")
    return 1 if found else 0


if __name__ == "__main__":
    sys.exit(main())
