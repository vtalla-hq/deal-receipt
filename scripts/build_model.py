"""Write the announcement-day workbook, with live formulas, from the three CSVs and docs/CONTRACT.md.

    uv run python scripts/build_model.py
    uv run python scripts/excel.py model/announcement/deal_receipt_2021.xlsx   # Excel fills in the values

Formulas below name rows instead of cells. Inside [ ]:
    revenue            this sheet's row, same column        Shaw!revenue   another sheet's row
    revenue@-1         one column to the left               revenue@2020A  that year, fixed
    revenue@2022E:2027E  those years, fixed                 $wacc          a single value (column D), fixed
    fact:Shaw.goodwill.FY#   a fact, # being the column's year
    as:general.tax_rate      an assumption for all years    series:rogers.growth   the column's year
    list:synergy.phase_in    the rows of an assumption      lever:margin_add       the live scenario
    count:rogers.growth      how many inputs each forecast year has
"""
import csv
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import DataTableFormula

ROOT = Path(__file__).resolve().parent.parent
OUTPUT = ROOT / "model" / "announcement" / "deal_receipt_2021.xlsx"

YEARS = ["2019A", "2020A", *(f"{y}E" for y in range(2021, 2028))]
COLUMN = {year: get_column_letter(4 + i) for i, year in enumerate(YEARS)}
FIRST_ROW = 5

BLUE, BLACK, GREEN = "0000FF", "000000", "008000"
GREY = PatternFill("solid", fgColor="E7E9EC")
YELLOW = PatternFill("solid", fgColor="FFF9DB")
THIN = Side(style="thin", color="808080")
MONEY = '#,##0;(#,##0);"-"'
MONEY1 = '#,##0.0;(#,##0.0);"-"'
PRICE = '#,##0.00;(#,##0.00);"-"'
PERCENT = '0.0%;(0.0%);"-"'
PERCENT2 = '0.00%;(0.00%);"-"'
MULTIPLE = '0.0"x";(0.0"x");"-"'
FACTOR = '0.0000;(0.0000);"-"'
WHOLE = "0"
ERROR = '0.000;(0.000);"-"'
MILLION = "1000000"


def read(name):
    with open(ROOT / "data" / name, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def fact_id(row):
    return f"{row['entity']}.{row['line']}.{row['period']}"


def words(name):
    text = re.sub(r"\b(ebitda|ev|eps|wacc|dcf|mts|bce|ppe)\b", lambda m: m[0].upper(), name.replace("_", " "))
    return text[:1].upper() + text[1:]


def show_zero(fmt):
    return fmt.replace('"-"', "0.00%" if "%" in fmt else "0")


def number(text):
    value = float(text)
    return int(value) if value.is_integer() else value


def fact_format(line, unit, value):
    if "beta" in line:
        return "0.00"
    if unit == "ratio":
        return PERCENT2
    if unit in ("shares", "CAD"):
        return "#,##0.0" if value % 1 else "#,##0"
    if unit == "Rogers shares per Shaw share":
        return "0.000000000"
    if unit.startswith("multiple"):
        return MULTIPLE
    if "per share" in unit:
        return "#,##0.00##"
    return "0.0" if unit == "year" else "#,##0;(#,##0);0"


# ---------------------------------------------------------------- the rows of each sheet

def heading(text, *columns):
    return {"id": None, "label": text, "columns": columns}


def row(id, label, unit, cells, fmt=MONEY, total=False, note=None):
    """cells maps a year or a span of years to a formula."""
    return {"id": id, "label": label, "unit": unit, "cells": cells, "fmt": fmt, "total": total, "note": note}


def one(id, label, unit, formula, fmt=MONEY, total=False, note=None):
    return row(id, label, unit, {"2019A": formula}, fmt, total, note)


HIST, FCST, AFTER = "2019A:2020A", "2021E:2027E", "2022E:2027E"
ALL = "2019A:2027E"
M = "CAD millions"

ASSETS = [("cash", "Cash"), ("working_assets", "Working assets, moving with revenue"), ("fixed_assets", "Fixed assets, with right-of-use assets"),
          ("intangibles", "Intangibles"), ("investments", "Investments"), ("other_assets", "Other long-term assets"),
          ("goodwill", "Goodwill")]
CLAIMS = [("debt", "Debt"), ("leases", "Leases"), ("working_liabilities", "Working liabilities, moving with revenue"),
          ("other_liabilities", "Other long-term liabilities"), ("deferred_tax", "Deferred tax"),
          ("equity", "Equity, with non-controlling interests")]


def add_facts(entity, *lines):
    """'a', '-b' -> the facts added up, with the year left open."""
    return "=" + "".join(f"{'-' if n[0] == '-' else '+'}[fact:{entity}.{n.lstrip('-')}.FY#]" for n in lines).lstrip("+")


def drivers(name, debt_note):
    n = name.lower()
    return [
        one("capex_share", "Capital spending, share of revenue", "ratio", f"=[as:{n}.capex_share]", PERCENT),
        one("depreciation_share", "Depreciation and amortization, share of revenue", "ratio",
            f"=[as:{n}.depreciation_share]", PERCENT),
        one("debt_rate", "Interest rate on opening debt", "ratio", f"=[as:{n}.debt_rate]", PERCENT2, note=debt_note),
        one("lease_rate", "Interest rate on opening leases", "ratio", f"=[as:{n}.lease_rate]", PERCENT2),
        one("lease_principal_share", "Lease principal repaid, share of opening leases", "ratio",
            f"=[as:{n}.lease_principal_share]", PERCENT),
        one("dividend_per_share", "Dividend per common share", "CAD per share", f"=[as:{n}.dividend_per_share]",
            "#,##0.000"),
        one("minimum_cash", "Minimum cash", M, f"=[as:{n}.minimum_cash]"),
        one("tax_rate", "Tax rate", "ratio", "=[as:general.tax_rate]", PERCENT),
    ]


def income_rows(name, depreciation, interest, other, tax):
    return [
        row("depreciation", "Depreciation and amortization", M,
            {HIST: add_facts(name, *depreciation), FCST: "=-[revenue]*[$depreciation_share]"}),
        row("restructuring", "Restructuring (0 in the forecast)", M, {HIST: add_facts(name, "restructuring"), FCST: 0}),
        row("interest", "Interest and other finance costs", M,
            {HIST: add_facts(name, *interest), FCST: "=-([debt@-1]*[$debt_rate]+[leases@-1]*[$lease_rate])"}),
        row("other", "Other income or expense (0 in the forecast)", M, {HIST: add_facts(name, *other), FCST: 0}),
        row("pretax", "Pretax income", M, {ALL: "=SUM([ebitda]:[other])"}, total=True),
        row("tax", "Income tax", M, {HIST: add_facts(name, *tax), FCST: "=-[$tax_rate]*[pretax]"}),
        row("net_income", "Net income", M, {ALL: "=[pretax]+[tax]"}, total=True),
    ]


def balance_and_cash_rows(name, history, dividends, buybacks=None):
    flat = "=[{0}@-1]"
    paid = "+[buybacks]" if buybacks else ""
    forecast = {
        "cash": "=[cash@-1]+[cash_change]",
        "working_assets": "=[working_assets@-1]*[revenue]/[revenue@-1]",
        "fixed_assets": "=[fixed_assets@-1]-[capex]-[lease_principal]+[depreciation]",
        "debt": "=[debt@-1]+[debt_change]",
        "leases": "=[leases@-1]+[new_leases]+[lease_principal]",
        "working_liabilities": "=[working_liabilities@-1]*[revenue]/[revenue@-1]",
        "equity": f"=[equity@-1]+[net_income]+[dividends]{paid}",
    }

    def lines(items):
        return [row(i, label, M, {HIST: add_facts(name, *history[i]), FCST: forecast.get(i, flat.format(i))})
                for i, label in items]

    return [
        heading("Balance sheet (all depreciation comes off fixed assets; intangibles and other balances stay flat)"),
        *lines(ASSETS),
        row("total_assets", "Total assets", M, {ALL: "=SUM([cash]:[goodwill])"}, total=True),
        *lines(CLAIMS),
        row("total_liabilities_equity", "Total liabilities and equity", M, {ALL: "=SUM([debt]:[equity])"}, total=True),
        row("balance_check", "Check: assets less liabilities and equity", M,
            {ALL: "=[total_assets]-[total_liabilities_equity]"}, ERROR),
        heading("Cash flow"),
        row("cf_net_income", "Net income", M, {FCST: "=[net_income]"}),
        row("cf_depreciation", "Add back depreciation and amortization", M, {FCST: "=-[depreciation]"}),
        row("change_working_capital", "Change in working capital", M,
            {FCST: "=-([working_assets]-[working_assets@-1])+([working_liabilities]-[working_liabilities@-1])"}),
        row("cfo", "Operating cash flow", M, {FCST: "=SUM([cf_net_income]:[change_working_capital])"}, total=True),
        row("capex", "Capital spending", M, {FCST: "=-[revenue]*[$capex_share]"}),
        row("lease_principal", "Lease principal repaid", M, {FCST: "=-[leases@-1]*[$lease_principal_share]"}),
        row("dividends", "Dividends", M, {FCST: dividends}),
        *([row("buybacks", "Share buybacks, estimated", M, {"2021E": buybacks, AFTER: 0})] if buybacks else []),
        row("debt_change", "Debt drawn (repaid)", M, {FCST: "=MAX([$minimum_cash]-[cash_before_debt],-[debt@-1])"}),
        row("cash_change", "Change in cash", M, {FCST: "=SUM([cfo]:[debt_change])"}, total=True),
        row("cash_before_debt", "Memo: cash before any debt is drawn or repaid", M,
            {FCST: f"=[cash@-1]+SUM([cfo]:[{'buybacks' if buybacks else 'dividends'}])"}),
        row("new_leases", "Memo: new leases, not cash", M, {FCST: "=-[lease_principal]"}),
        row("cash_check", "Check: closing cash less opening cash and flows", M,
            {FCST: f"=[cash]-([cash@-1]+[cfo]+[capex]+[lease_principal]+[dividends]{paid}+[debt]-[debt@-1])"}, ERROR),
    ]


def history_checks(name, pairs):
    return [heading("Check: grouped history less the printed totals"),
            *(row(f"printed_{i}", label, M, {HIST: f"=[{i}]-[fact:{name}.{fact}.FY#]"}, ERROR)
              for i, label, fact in pairs)]


ROGERS = [
    heading("Drivers (2020A and before: actual)"),
    row("growth", "Revenue growth", "ratio",
        {"2020A": "=[revenue]/[revenue@-1]-1", FCST: "=[series:rogers.growth]+[lever:growth_add]"}, PERCENT),
    row("margin", "Adjusted EBITDA margin", "ratio",
        {HIST: "=[ebitda]/[revenue]", FCST: "=[as:rogers.margin]+[lever:margin_add]"}, PERCENT),
    *drivers("Rogers", "Average rate after hedges"),
    heading("Income statement"),
    row("revenue", "Revenue", M, {HIST: add_facts("Rogers", "revenue"), FCST: "=[revenue@-1]*(1+[growth])"}),
    row("ebitda", "Adjusted EBITDA", M,
        {HIST: add_facts("Rogers", "revenue", "operating_costs"), FCST: "=[revenue]*[margin]"}, total=True),
    *income_rows("Rogers", ["depreciation_amortization"], ["finance_costs"], ["other_income_expense"], ["income_tax"]),
    row("shares", "Basic shares", "millions",
        {HIST: add_facts("Rogers", "weighted_shares_basic"), FCST: "=[shares@-1]"}, MONEY1),
    row("eps", "Earnings per share", "CAD per share", {ALL: "=[net_income]/[shares]"}, PRICE, total=True),
    *balance_and_cash_rows("Rogers", {
        "cash": ["cash"],
        "working_assets": ["accounts_receivable", "inventories", "contract_assets_current", "other_current_assets",
                           "derivatives_current_assets"],
        "fixed_assets": ["ppe"], "intangibles": ["intangibles"], "investments": ["investments"],
        "other_assets": ["derivatives_long_term_assets", "financing_receivables", "other_long_term_assets"],
        "goodwill": ["goodwill"],
        "debt": ["short_term_borrowings", "long_term_debt_current", "long_term_debt"],
        "leases": ["lease_liabilities_current", "lease_liabilities"],
        "working_liabilities": ["accounts_payable", "income_tax_payable", "other_current_liabilities",
                                "contract_liabilities_current"],
        "other_liabilities": ["provisions_long_term", "other_long_term_liabilities"],
        "deferred_tax": ["deferred_tax_liabilities"], "equity": ["total_equity"],
    }, "=-[$dividend_per_share]*[shares]"),
    heading("Leverage, on Rogers' own definition"),
    row("derivative_assets", "Net debt derivative assets", M,
        {HIST: add_facts("Rogers", "net_debt_derivative_assets"), FCST: "=[derivative_assets@-1]"}),
    row("leverage", "Adjusted net debt over adjusted EBITDA", "multiple",
        {ALL: "=([debt]+[leases]-[cash]+[derivative_assets])/[ebitda]"}, MULTIPLE, total=True),
    *history_checks("Rogers", [
        ("ebitda", "Adjusted EBITDA", "adjusted_ebitda"), ("pretax", "Pretax income", "pretax_income"),
        ("net_income", "Net income", "net_income"), ("total_assets", "Total assets", "total_assets"),
        ("total_liabilities_equity", "Total liabilities and equity", "total_liabilities_and_equity")]),
    row("printed_eps", "Earnings per share, in whole cents", "cents",
        {HIST: "=ROUND([eps]*100,0)-[fact:Rogers.eps_basic.FY#]*100"}, ERROR),
    row("printed_leverage", "Leverage, to one decimal", "multiple",
        {HIST: "=ROUND([leverage],1)-[fact:Rogers.debt_leverage_ratio.FY#]"}, ERROR),
]

SHAW = [
    heading("Drivers (2020A and before: actual)"),
    row("growth_wireline", "Wireline revenue growth", "ratio",
        {"2020A": "=[revenue_wireline]/[revenue_wireline@-1]-1",
         FCST: "=[series:shaw.growth_wireline]+[lever:growth_add]"}, PERCENT),
    row("growth_wireless", "Wireless revenue growth", "ratio",
        {"2020A": "=[revenue_wireless]/[revenue_wireless@-1]-1",
         FCST: "=[series:shaw.growth_wireless]+[lever:growth_add]"}, PERCENT),
    row("margin_wireline", "Wireline EBITDA margin", "ratio",
        {HIST: "=[ebitda_wireline]/[revenue_wireline]", FCST: "=[as:shaw.margin_wireline]+[lever:margin_add]"}, PERCENT),
    row("margin_wireless", "Wireless EBITDA margin", "ratio",
        {HIST: "=[ebitda_wireless]/[revenue_wireless]", FCST: "=[series:shaw.margin_wireless]+[lever:margin_add]"},
        PERCENT),
    one("eliminations_share", "Eliminations, share of segment revenue in 2020", "ratio",
        "=[revenue_eliminations@2020A]/([revenue_wireline@2020A]+[revenue_wireless@2020A])", PERCENT2),
    *drivers("Shaw", None),
    one("common_shares", "Common shares in the agreement", "millions",
        f"=([fact:Shaw.class_a_shares.2021-03-12]+[fact:Shaw.class_b_shares.2021-03-12])/{MILLION}", MONEY1),
    one("preferred_dividend", "Preferred dividend", M, "=-[fact:Shaw.preferred_dividends.FY2020]"),
    one("shares_bought_back", "Shares bought back between August 2020 and the agreement", "millions",
        f"=([fact:Shaw.class_a_shares.FY2020]+[fact:Shaw.class_b_shares.FY2020])/{MILLION}-[$common_shares]", MONEY1),
    one("buyback_price", "Their price: an estimate, the price before the deal", "CAD per share",
        "=[as:shaw.buyback_price]", PRICE),
    heading("Income statement (Shaw's fiscal year to August stands in for the calendar year)"),
    row("revenue_wireline", "Wireline revenue", M,
        {HIST: add_facts("Shaw", "revenue_wireline"), FCST: "=[revenue_wireline@-1]*(1+[growth_wireline])"}),
    row("revenue_wireless", "Wireless revenue", M,
        {HIST: add_facts("Shaw", "revenue_wireless"), FCST: "=[revenue_wireless@-1]*(1+[growth_wireless])"}),
    row("revenue_eliminations", "Intersegment eliminations", M,
        {HIST: add_facts("Shaw", "revenue_eliminations"),
         FCST: "=[$eliminations_share]*([revenue_wireline]+[revenue_wireless])"}),
    row("revenue", "Revenue", M, {ALL: "=SUM([revenue_wireline]:[revenue_eliminations])"}, total=True),
    row("ebitda_wireline", "Wireline adjusted EBITDA", M,
        {HIST: add_facts("Shaw", "adjusted_ebitda_wireline"), FCST: "=[revenue_wireline]*[margin_wireline]"}),
    row("ebitda_wireless", "Wireless adjusted EBITDA", M,
        {HIST: add_facts("Shaw", "adjusted_ebitda_wireless"), FCST: "=[revenue_wireless]*[margin_wireless]"}),
    row("ebitda", "Adjusted EBITDA", M, {ALL: "=[ebitda_wireline]+[ebitda_wireless]"}, total=True),
    *income_rows("Shaw", ["depreciation_amortization", "amortization_equipment_revenue", "amortization_equipment_costs"],
                 ["interest", "financing_cost_amortization"], ["equity_income", "loss_on_associate", "other_gains"],
                 ["current_tax", "deferred_tax"]),
    *balance_and_cash_rows("Shaw", {
        "cash": ["cash"],
        "working_assets": ["accounts_receivable", "inventories", "other_current_assets", "contract_assets_current"],
        "fixed_assets": ["ppe"], "intangibles": ["intangibles"], "investments": ["investments"],
        "other_assets": ["other_long_term_assets", "deferred_tax_assets", "contract_assets_long_term"],
        "goodwill": ["goodwill"],
        "debt": ["short_term_borrowings", "long_term_debt_current", "long_term_debt"],
        "leases": ["lease_liabilities_current", "lease_liabilities"],
        "working_liabilities": ["accounts_payable", "provisions_current", "income_tax_payable",
                                "contract_liabilities_current", "derivatives_current"],
        "other_liabilities": ["other_long_term_liabilities", "provisions_long_term", "deferred_credits",
                              "contract_liabilities_long_term"],
        "deferred_tax": ["deferred_tax_liabilities"], "equity": ["total_equity"],
    }, "=-[$dividend_per_share]*[$common_shares]-[$preferred_dividend]", "=-[$shares_bought_back]*[$buyback_price]"),
    heading("Free cash flow before interest (new leases count as spending)"),
    row("fcf_ebitda", "Adjusted EBITDA", M, {FCST: "=[ebitda]"}),
    row("fcf_tax", "Tax on EBITDA less depreciation and amortization", M,
        {FCST: "=-[$tax_rate]*([ebitda]+[depreciation])"}),
    row("fcf_capex", "Capital spending", M, {FCST: "=[capex]"}),
    row("fcf_new_leases", "New leases", M, {FCST: "=-[new_leases]"}),
    row("fcf_working_capital", "Change in working capital", M, {FCST: "=[change_working_capital]"}),
    row("free_cash_flow", "Free cash flow", M, {FCST: "=SUM([fcf_ebitda]:[fcf_working_capital])"}, total=True),
    *history_checks("Shaw", [
        ("revenue", "Revenue", "revenue"), ("ebitda", "Adjusted EBITDA", "adjusted_ebitda"),
        ("pretax", "Pretax income", "pretax_income"), ("net_income", "Net income", "net_income"),
        ("total_assets", "Total assets", "total_assets"),
        ("total_liabilities_equity", "Total liabilities and equity", "total_liabilities_and_equity")]),
]


def bank_rows(bank, opinion_date):
    b = bank.lower()

    def rate(line, label, fmt=PERCENT):
        return one(f"{line}_{b}", label, "ratio" if fmt == PERCENT else "number",
                   f"=[fact:{bank}.{line}.{opinion_date}]", fmt)

    return [
        heading(f"Cost of capital from {bank}'s inputs"),
        rate("risk_free_rate", "Risk-free rate"), rate("levered_beta", "Levered beta", "0.00"),
        rate("equity_risk_premium", "Equity risk premium"), rate("size_premium", "Size premium"),
        one(f"cost_of_equity_{b}", "Cost of equity", "ratio",
            f"=[$risk_free_rate_{b}]+[$levered_beta_{b}]*[$equity_risk_premium_{b}]+[$size_premium_{b}]",
            PERCENT2, True),
        rate("cost_of_debt_pretax", "Cost of debt before tax"), rate("tax_rate", "Tax rate"),
        rate("debt_weight", "Debt, share of capital"),
        one(f"wacc_{b}", "Cost of capital", "ratio",
            f"=(1-[$debt_weight_{b}])*[$cost_of_equity_{b}]"
            f"+[$debt_weight_{b}]*[$cost_of_debt_pretax_{b}]*(1-[$tax_rate_{b}])", PERCENT2, True),
    ]


DCF = [
    *bank_rows("CIBC", "2021-03-12"), *bank_rows("TD", "2021-03-13"),
    heading("Rates used"),
    one("wacc_average", "Average of the two", "ratio", "=AVERAGE([$wacc_cibc],[$wacc_td])", PERCENT2),
    one("wacc_adjustment", "Scenario and sensitivity adjustment", "ratio",
        "=[lever:cost_of_capital_add]+[Sensitivity!$adder_cost_of_capital]", PERCENT2),
    one("wacc", "Cost of capital", "ratio", "=[$wacc_average]+[$wacc_adjustment]", PERCENT2, True),
    one("growth", "Growth after 2027", "ratio", 
        "=[as:dcf.terminal_growth]+[lever:growth_add]+[Sensitivity!$adder_growth]", PERCENT2, True),
    heading("Free cash flow, discounted to closing, the start of 2022"),
    row("fcf", "Shaw free cash flow", M, {FCST: "=[Shaw!free_cash_flow]"}),
    row("year_number", "Years from closing to the year's end", "years",
        {"2021E": 0, AFTER: "=[year_number@-1]+1"}, WHOLE),
    row("discount_factor", "Discount factor, middle of the year", "factor",
        {AFTER: "=1/(1+[$wacc])^AVERAGE([year_number@-1],[year_number])"}, FACTOR),
    row("pv_fcf", "Present value", M, {AFTER: "=[fcf]*[discount_factor]"}, total=True),
    heading("Value with growth after 2027"),
    one("pv_fcf_total", "Present value of 2022E to 2027E", M, "=SUM([pv_fcf@2022E:2027E])"),
    one("growth_spending", "Spending for fixed assets to grow with revenue", M,
        "=-[$growth]*[Shaw!fixed_assets@2027E]/(1+[$growth])",
        note="Over 1 plus growth, because the value after 2027 multiplies by it"),
    one("terminal_fcf", "Free cash flow of a steady year: spending covers depreciation and growth", M,
        "=([Shaw!ebitda@2027E]+[Shaw!depreciation@2027E])*(1-[as:general.tax_rate])+[Shaw!change_working_capital@2027E]"
        "+[$growth_spending]"),
    one("pv_terminal_growth", "Present value after 2027", M,
        "=[$terminal_fcf]*(1+[$growth])/([$wacc]-[$growth])*SQRT(1+[$wacc])/(1+[$wacc])^[year_number@2027E]"),
    one("ev_growth", "Enterprise value", M, "=[$pv_fcf_total]+[$pv_terminal_growth]", total=True),
    one("terminal_share", "Part of the value that lies after 2027", "ratio", "=[$pv_terminal_growth]/[$ev_growth]", PERCENT),
    heading("Value with an EBITDA multiple at the end of 2027"),
    one("terminal_multiple", "Middle of the CIBC and TD terminal multiples", "multiple",
        "=AVERAGE([fact:CIBC.terminal_multiple_low.2021-03-12],[fact:CIBC.terminal_multiple_high.2021-03-12],"
        "[fact:TD.terminal_multiple_low.2021-03-13],[fact:TD.terminal_multiple_high.2021-03-13])", MULTIPLE),
    one("terminal_ebitda", "Shaw EBITDA, 2027E", M, "=[Shaw!ebitda@2027E]"),
    one("pv_terminal_multiple", "Present value after 2027", M,
        "=[$terminal_multiple]*[$terminal_ebitda]/(1+[$wacc])^[year_number@2027E]"),
    one("ev_multiple", "Enterprise value", M, "=[$pv_fcf_total]+[$pv_terminal_multiple]", total=True),
    one("implied_growth", "Growth after 2027 that the multiple implies", "ratio",
        "=([$pv_terminal_multiple]*[$wacc]-[$pv_terminal_year])"
        "/([$pv_terminal_multiple]+[$pv_terminal_year]-[$pv_fixed_assets])", PERCENT2,
        note="The growth that makes the growth method give the same value, paying for that growth"),
    one("pv_terminal_year", "Memo: the steady year before spending on growth, discounted as in the growth method", M,
        "=([$terminal_fcf]-[$growth_spending])*SQRT(1+[$wacc])/(1+[$wacc])^[year_number@2027E]"),
    one("pv_fixed_assets", "Memo: Shaw's fixed assets in 2027E, discounted the same way", M,
        "=[Shaw!fixed_assets@2027E]*SQRT(1+[$wacc])/(1+[$wacc])^[year_number@2027E]"),
    heading("Value per Shaw share"),
    one("net_debt_and_preferred", "Debt, leases and preferred shares, less cash, 2021E", M,
        "=[Shaw!debt@2021E]+[Shaw!leases@2021E]+[Deal!$preferred_redemption]-[Shaw!cash@2021E]"),
    one("equity_value", "Equity value, growth method", M, "=[$ev_growth]-[$net_debt_and_preferred]"),
    one("equity_value_multiple", "Equity value, multiple method", M, "=[$ev_multiple]-[$net_debt_and_preferred]"),
    one("diluted_shares", "Shares, with options by the treasury method", "millions",
        "=[Shaw!$common_shares]+[Deal!$options]*MAX(0,1-[Deal!$exercise_price]/[Deal!$offer_price])", MONEY1,
        note="Options are diluted at the offer price, not at the value below"),
    one("value_per_share", "Value per share, growth method", "CAD per share", "=[$equity_value]/[$diluted_shares]",
        PRICE, True),
    one("value_per_share_multiple", "Value per share, multiple method", "CAD per share",
        "=[$equity_value_multiple]/[$diluted_shares]", PRICE, True),
]

DEALS = [("dery", "2020-10-21"), ("mts", "2016-05-02"), ("bell_aliant", "2014-07-23"),
         ("mountain_cable", "2013-01-14"), ("bce_2007", "2007-06-30")]


def comps_rows(notes):
    first, last = DEALS[0][0], DEALS[-1][0]
    multiples = f"[${first}_multiple]:[${last}_multiple]"

    def per_share(name, label):
        return one(f"value_per_share_{name}", f"Value per Shaw share at the {label} multiple", "CAD per share",
                   f"=([$multiple_{name}]*[$ebitda_base]-[$net_debt_at_announcement])/[DCF!$diluted_shares]", PRICE,
                   name == "median", "Options are diluted at the offer price")

    return [
        heading("Precedent deals in CIBC's opinion: enterprise value over EBITDA"),
        *(one(f"{d}_multiple", f"{notes[d]} ({date[:4]})", "multiple", f"=[fact:Precedent.{d}_ev_ebitda.{date}]", MULTIPLE)
          for d, date in DEALS),
        heading("Range"),
        one("multiple_low", "Lowest", "multiple", f"=MIN({multiples})", MULTIPLE),
        one("multiple_median", "Median", "multiple", f"=MEDIAN({multiples})", MULTIPLE),
        one("multiple_average", "Average", "multiple", f"=AVERAGE({multiples})", MULTIPLE),
        one("multiple_high", "Highest", "multiple", f"=MAX({multiples})", MULTIPLE),
        heading("What the range says about Shaw"),
        one("ebitda_base", "Shaw adjusted EBITDA, FY2020", M, "=[Shaw!ebitda@2020A]"),
        one("net_debt_at_announcement", "Debt, leases and preferred shares, less cash, FY2020 after the buybacks", M,
            "=[Shaw!debt@2020A]+[Shaw!leases@2020A]+[Deal!$preferred_redemption]"
            "-([Shaw!cash@2020A]+[Shaw!buybacks@2021E])"),
        per_share("low", "lowest"), per_share("median", "median"), per_share("high", "highest"),
        heading("This deal"),
        one("deal_multiple", "Enterprise value paid over FY2020 EBITDA", "multiple", "=[Deal!$ev_paid]/[$ebitda_base]",
            MULTIPLE, True),
        one("cibc_multiple", "CIBC's figure for this deal", "multiple",
            "=[fact:Precedent.shaw_ev_ebitda.2021-03-15]", MULTIPLE, note="On the twelve months to February 2021"),
        one("offer_price", "Offer price", "CAD per share", "=[Deal!$offer_price]", PRICE),
    ]


DEAL = [
    heading("Terms"),
    one("offer_price", "Price for each share outside the family", "CAD per share",
        "=[fact:Deal.offer_price.2021-03-15]", PRICE),
    one("family_cash", "Cash for each family share", "CAD per share", "=[fact:Deal.family_cash_per_share.2021-03-13]", PRICE),
    one("exchange_ratio", "Rogers shares for each family share", "ratio",
        "=[fact:Deal.family_exchange_ratio.2021-03-13]", "0.000000000"),
    one("shaw_shares", "Shaw common shares", "millions", "=[Shaw!$common_shares]", "#,##0.000"),
    one("family_shares", "Of which the family's", "millions",
        f"=[fact:Deal.family_shaw_shares.2021-03-12]/{MILLION}", "#,##0.000"),
    one("new_shares", "New Rogers shares, a fixed number", "millions",
        f"=[fact:Deal.family_rogers_shares.2021-03-13]/{MILLION}", "#,##0.000"),
    one("issue_price", "Rogers share price in the exchange", "CAD per share",
        "=([$offer_price]-[$family_cash])/[$exchange_ratio]", PRICE,
        note="Worked out from the offer price, so it moves with it"),
    one("options", "Shaw options", "millions", f"=[fact:Shaw.options_outstanding.FY2020]/{MILLION}", "#,##0.000"),
    one("exercise_price", "Average exercise price", "CAD per share", "=[fact:Shaw.options_exercise_price.FY2020]", PRICE),
    one("preferred_shares", "Shaw preferred shares", "millions",
        f"=([fact:Shaw.preferred_shares_a.FY2020]+[fact:Shaw.preferred_shares_b.FY2020])/{MILLION}", "#,##0.000"),
    heading("Uses of money"),
    one("cash_to_shareholders", "Cash to Shaw shareholders", M,
        "=[$offer_price]*([$shaw_shares]-[$family_shares])+[$family_cash]*[$family_shares]"),
    one("share_value", "Rogers shares to the family", M, "=[$new_shares]*[$issue_price]"),
    one("options_cost", "Options cashed out", M, "=[$options]*MAX(0,[$offer_price]-[$exercise_price])"),
    one("preferred_redemption", "Preferred shares redeemed", M, "=[$preferred_shares]*[as:deal.preferred_redemption_price]"),
    one("fees", "Fees", M, "=[as:deal.fees_share]*[$equity_price]",
        note="Charged to equity at closing, never to earnings"),
    one("total_uses", "Total uses", M, "=SUM([$cash_to_shareholders]:[$fees])", total=True),
    heading("Sources of money"),
    one("source_shares", "Rogers shares issued", M, "=[$share_value]"),
    one("new_debt", "New debt", M, "=[$total_uses]-[$share_value]",
        note="Rogers' spare cash has already repaid debt in 2021E"),
    one("total_sources", "Total sources", M, "=[$source_shares]+[$new_debt]", total=True),
    heading("Goodwill"),
    one("equity_price", "Price of the common shares", M, "=[$cash_to_shareholders]+[$share_value]"),
    one("purchase_price", "Purchase price, with options", M, "=[$equity_price]+[$options_cost]", total=True),
    one("shaw_equity", "Shaw equity, 2021E", M, "=[Shaw!equity@2021E]"),
    one("less_preferred", "Less preferred shares redeemed", M, "=-[$preferred_redemption]"),
    one("less_old_goodwill", "Less Shaw's old goodwill", M, "=-[Shaw!goodwill@2021E]"),
    one("uplift", "Customer relationships uplift", M, "=[as:deal.customer_relationships_share]*[$equity_price]"),
    one("less_deferred_tax", "Less deferred tax on the uplift", M, "=-[$uplift_deferred_tax]"),
    one("net_assets_acquired", "Net assets acquired", M, "=SUM([$shaw_equity]:[$less_deferred_tax])", total=True),
    one("goodwill", "Goodwill", M, "=[$purchase_price]-[$net_assets_acquired]", total=True),
    one("uplift_deferred_tax", "Memo: deferred tax on the uplift", M, "=[as:general.tax_rate]*[$uplift]"),
    one("goodwill_debt_at_fair_value", "Memo: goodwill if Shaw's debt came over at fair value", M,
        "=[$goodwill]+([fact:Shaw.long_term_debt_fair_value.FY2020]-[fact:Shaw.long_term_debt.FY2020]"
        "-[fact:Shaw.long_term_debt_current.FY2020])*(1-[as:general.tax_rate])", note="On FY2020 values. No cash changes"),
    heading("Enterprise value paid"),
    one("ev_equity", "Common shares and options", M, "=[$equity_price]+[$options_cost]"),
    one("ev_net_debt", "Net debt and preferred shares at the announcement", M, "=[Comps!$net_debt_at_announcement]"),
    one("ev_paid", "Enterprise value paid, at the announcement", M, "=[$ev_equity]+[$ev_net_debt]", total=True,
        note="The release rounds this to $26 billion"),
    one("ev_net_debt_closing", "Net debt and preferred shares at closing", M, "=[DCF!$net_debt_and_preferred]"),
    one("ev_paid_closing", "Enterprise value paid, at closing", M, "=[$ev_equity]+[$ev_net_debt_closing]", total=True,
        note="Used for net value and the return on the deal"),
]


def closing_rows():
    adjustments = {
        "intangibles": "=[Deal!$uplift]", "goodwill": "=[Deal!$goodwill]-[closing_goodwill@=E]",
        "debt": "=[Deal!$new_debt]", "deferred_tax": "=[Deal!$uplift_deferred_tax]",
        "equity": "=-[closing_equity@=E]+[Deal!$share_value]-[Deal!$fees]",
    }

    def line(i, label):
        return row(f"closing_{i}", label, M, {
            "2019A": f"=[Rogers!{i}@2021E]", "2020A": f"=[Shaw!{i}@2021E]", "2021E": adjustments.get(i, 0),
            "2022E": f"=SUM([closing_{i}@=D]:[closing_{i}@=F])"})

    four = "2019A:2022E"
    return [
        heading("Balance sheet at closing, the start of 2022", "Rogers 2021E", "Shaw 2021E", "Adjustments", "Closing"),
        *(line(*a) for a in ASSETS),
        row("closing_total_assets", "Total assets", M, {four: "=SUM([closing_cash]:[closing_goodwill])"}, total=True),
        *(line(*c) for c in CLAIMS),
        row("closing_total_liabilities_equity", "Total liabilities and equity", M,
            {four: "=SUM([closing_debt]:[closing_equity])"}, total=True),
        row("closing_balance_check", "Check: assets less liabilities and equity", M,
            {four: "=[closing_total_assets]-[closing_total_liabilities_equity]"}, ERROR),
        one("leverage_closing", "Leverage at closing, on 2021E EBITDA without synergies", "multiple",
            "=([closing_debt@=G]+[closing_leases@=G]-[closing_cash@=G]+[Rogers!derivative_assets@2021E])"
            "/([Rogers!ebitda@2021E]+[Shaw!ebitda@2021E])", MULTIPLE, True),
        one("leverage_2020", "The same on FY2020 debt, cash and EBITDA, plus the new debt", "multiple",
            "=([Rogers!debt@2020A]+[Rogers!leases@2020A]-[Rogers!cash@2020A]+[Rogers!derivative_assets@2020A]"
            "+[Shaw!debt@2020A]+[Shaw!leases@2020A]-([Shaw!cash@2020A]+[Shaw!buybacks@2021E])+[Deal!$new_debt])"
            "/([Rogers!ebitda@2020A]+[Shaw!ebitda@2020A])", MULTIPLE, True),
    ]


def merged_balance(i, label):
    both = f"=[Rogers!{i}]+[Shaw!{i}]"
    formula = {
        "cash": "=[cash@-1]+[cash_change]", "working_assets": both, "working_liabilities": both, "leases": both,
        "fixed_assets": "=[fixed_assets@-1]-[capex]-[lease_principal]+[depreciation]",
        "intangibles": "=[intangibles@-1]+[uplift_amortization]",
        "debt": "=[debt_rogers]+[debt_shaw]+[debt_deal]",
        "deferred_tax": "=[deferred_tax@-1]+[deferred_tax_unwind]",
        "equity": "=[equity@-1]+[net_income]+[dividends]",
    }.get(i, f"=[{i}@-1]")
    return row(i, label, M, {"2021E": f"=[closing_{i}@=G]", AFTER: formula})


BOTH = "=[Rogers!{0}]+[Shaw!{0}]"
PROFORMA = [
    *closing_rows(),
    heading("Synergies and integration costs"),
    one("run_rate", "Synergies at full run-rate, live scenario", "CAD millions per year",
        "=[as:synergy.run_rate]*[lever:synergy_multiple]+[Sensitivity!$adder_synergies]"),
    one("integration_multiple", "Integration costs over the run-rate, live scenario", "multiple",
        "=[as:synergy.integration_cost_multiple]*[lever:integration_multiple]", MULTIPLE),
    row("years_since_closing", "Years since closing", "years", {"2021E": 0, AFTER: "=[years_since_closing@-1]+1"}, WHOLE),
    row("synergy_year", "Synergy year, after the scenario's delay", "years",
        {AFTER: "=[years_since_closing]-[lever:synergy_delay_years]"}, WHOLE),
    row("phase_in", "Share of the run-rate earned", "ratio",
        {AFTER: "=IF([synergy_year]<1,0,INDEX([list:synergy.phase_in],"
                "MIN([synergy_year],ROWS([list:synergy.phase_in]))))"}, PERCENT),
    row("integration_timing", "Share of the integration cost spent", "ratio",
        {AFTER: "=IF(OR([synergy_year]<1,[synergy_year]>ROWS([list:synergy.integration_timing])),0,"
                "INDEX([list:synergy.integration_timing],[synergy_year]))"}, PERCENT),
    heading("Income statement of the merged company"),
    row("revenue", "Revenue", M, {AFTER: BOTH.format("revenue")}),
    row("ebitda_before_synergies", "Adjusted EBITDA before synergies", M, {AFTER: BOTH.format("ebitda")}),
    row("synergies", "Synergies", M, {AFTER: "=[$run_rate]*[phase_in]"}),
    row("ebitda", "Adjusted EBITDA", M, {AFTER: "=[ebitda_before_synergies]+[synergies]"}, total=True),
    row("depreciation", "Depreciation and amortization", M, {AFTER: BOTH.format("depreciation")}),
    row("uplift_amortization", "Amortization of the customer relationships uplift", M,
        {AFTER: "=-[Deal!$uplift]/[as:deal.customer_relationships_life]"}),
    row("restructuring", "Restructuring (0 in the forecast)", M, {AFTER: BOTH.format("restructuring")}),
    row("integration", "Integration costs", M, {AFTER: "=-[$run_rate]*[$integration_multiple]*[integration_timing]"}),
    row("interest", "Interest", M, {AFTER: "=-SUM([interest_debt_rogers]:[interest_leases])"}),
    row("other", "Other income or expense (0 in the forecast)", M, {AFTER: BOTH.format("other")}),
    row("pretax", "Pretax income", M, {AFTER: "=SUM([ebitda]:[other])"}, total=True),
    row("tax", "Income tax", M, {AFTER: "=-[as:general.tax_rate]*[pretax]"}),
    row("net_income", "Net income", M, {AFTER: "=[pretax]+[tax]"}, total=True),
    row("shares", "Basic shares", "millions", {AFTER: "=[Rogers!shares]+[Deal!$new_shares]"}, MONEY1),
    row("eps", "Earnings per share", "CAD per share", {AFTER: "=[net_income]/[shares]"}, PRICE, True),
    heading("Balance sheet of the merged company (2021E column: at closing)"),
    *(merged_balance(*a) for a in ASSETS),
    row("total_assets", "Total assets", M, {"2021E:2027E": "=SUM([cash]:[goodwill])"}, total=True),
    *(merged_balance(*c) for c in CLAIMS),
    row("total_liabilities_equity", "Total liabilities and equity", M, {"2021E:2027E": "=SUM([debt]:[equity])"},
        total=True),
    row("balance_check", "Check: assets less liabilities and equity", M,
        {"2021E:2027E": "=[total_assets]-[total_liabilities_equity]"}, ERROR),
    heading("Cash flow of the merged company"),
    row("cf_net_income", "Net income", M, {AFTER: "=[net_income]"}),
    row("cf_depreciation", "Add back depreciation and amortization, with the uplift", M,
        {AFTER: "=-[depreciation]-[uplift_amortization]"}),
    row("deferred_tax_unwind", "Deferred tax on the uplift, not cash", M,
        {AFTER: "=[as:general.tax_rate]*[uplift_amortization]"}),
    row("change_working_capital", "Change in working capital", M, {AFTER: BOTH.format("change_working_capital")}),
    row("cfo", "Operating cash flow", M, {AFTER: "=SUM([cf_net_income]:[change_working_capital])"}, total=True),
    row("capex", "Capital spending", M, {AFTER: BOTH.format("capex")}),
    row("lease_principal", "Lease principal repaid", M, {AFTER: BOTH.format("lease_principal")}),
    row("dividends", "Dividends", M, {AFTER: "=-[Rogers!$dividend_per_share]*[shares]"}),
    row("debt_change", "Debt drawn (repaid)", M,
        {AFTER: "=MAX([$minimum_cash]-[cash_before_debt],-([debt_deal@-1]+[debt_rogers@-1]))"}),
    row("cash_change", "Change in cash", M, {AFTER: "=SUM([cfo]:[debt_change])"}, total=True),
    row("cash_before_debt", "Memo: cash before any debt is drawn or repaid", M,
        {AFTER: "=[cash@-1]+SUM([cfo]:[dividends])"}),
    one("minimum_cash", "Memo: minimum cash, both companies", M, "=[Rogers!$minimum_cash]+[Shaw!$minimum_cash]"),
    row("cash_check", "Check: closing cash less opening cash and flows", M,
        {AFTER: "=[cash]-([cash@-1]+[cfo]+[capex]+[lease_principal]+[dividends]+[debt]-[debt@-1])"}, ERROR),
    heading("Debt: free cash repays the deal debt first, then old Rogers debt"),
    row("debt_rogers", "Old Rogers debt", M,
        {"2021E": "=[closing_debt@=D]", AFTER: "=[debt_rogers@-1]+[debt_change]-([debt_deal]-[debt_deal@-1])"}),
    row("debt_shaw", "Old Shaw debt", M, {"2021E": "=[closing_debt@=E]", AFTER: "=[debt_shaw@-1]"}),
    row("debt_deal", "Deal debt", M,
        {"2021E": "=[closing_debt@=F]", AFTER: "=[debt_deal@-1]+MAX([debt_change],-[debt_deal@-1])"}),
    one("deal_debt_rate", "Interest rate on deal debt, live scenario", "ratio",
        "=[as:deal.debt_rate]+[lever:deal_debt_rate_add]+[Sensitivity!$adder_debt_rate]", PERCENT2),
    row("interest_debt_rogers", "Interest on old Rogers debt", M, {AFTER: "=[debt_rogers@-1]*[Rogers!$debt_rate]"}),
    row("interest_debt_shaw", "Interest on old Shaw debt", M, {AFTER: "=[debt_shaw@-1]*[Shaw!$debt_rate]"}),
    row("interest_debt_deal", "Interest on deal debt", M, {AFTER: "=[debt_deal@-1]*[$deal_debt_rate]"}),
    row("interest_leases", "Interest on leases", M,
        {AFTER: "=[Rogers!leases@-1]*[Rogers!$lease_rate]+[Shaw!leases@-1]*[Shaw!$lease_rate]"}),
    row("leverage", "Adjusted net debt over adjusted EBITDA", "multiple",
        {AFTER: "=([debt]+[leases]-[cash]+[Rogers!derivative_assets])/[ebitda]"}, MULTIPLE, True),
    heading("Dividend payout, on Rogers' two definitions"),
    row("payout", "Dividends over net income", "ratio", {AFTER: "=-[dividends]/[net_income]"}, PERCENT, True),
    row("free_cash_flow", "EBITDA less capital spending, interest on borrowings and tax paid", M,
        {AFTER: "=[ebitda]+[capex]-SUM([interest_debt_rogers]:[interest_debt_deal])+[tax]+[deferred_tax_unwind]"}),
    row("payout_free_cash_flow", "Dividends over free cash flow", "ratio", {AFTER: "=-[dividends]/[free_cash_flow]"},
        PERCENT, True),
]


def against_alone(name):
    return {AFTER: f"=[{name}]/[eps_alone]-1"}


ACCRETION = [
    heading("As reported"),
    row("eps_alone", "Rogers alone", "CAD per share", {AFTER: "=[Rogers!eps]"}, PRICE),
    row("eps_merged", "Merged company", "CAD per share", {AFTER: "=[ProForma!eps]"}, PRICE),
    row("accretion", "Accretion (dilution)", "ratio", against_alone("eps_merged"), PERCENT, True),
    heading("Before uplift amortization and integration costs, after tax"),
    row("add_back", "Uplift amortization and integration costs, after tax", M,
        {AFTER: "=-([ProForma!uplift_amortization]+[ProForma!integration])*(1-[as:general.tax_rate])"}),
    row("eps_cash_merged", "Merged company, \"cash\" earnings per share", "CAD per share",
        {AFTER: "=([ProForma!net_income]+[add_back])/[ProForma!shares]"}, PRICE),
    row("accretion_cash", "Accretion (dilution)", "ratio", against_alone("eps_cash_merged"), PERCENT, True),
    heading("Without synergies or their integration costs"),
    row("synergies_after_tax", "Synergies less integration costs, after tax", M,
        {AFTER: "=([ProForma!synergies]+[ProForma!integration])*(1-[as:general.tax_rate])"}),
    row("interest_saved", "Interest saved on the cash they brought in, after tax", M,
        {AFTER: "=[cash_from_synergies@-1]*[ProForma!$deal_debt_rate]*(1-[as:general.tax_rate])"}),
    row("cash_from_synergies", "Cash they have brought in so far", M,
        {"2021E": 0, AFTER: "=[cash_from_synergies@-1]+[synergies_after_tax]+[interest_saved]"}),
    row("eps_no_synergies", "Merged company without synergies", "CAD per share",
        {AFTER: "=([ProForma!net_income]-[synergies_after_tax]-[interest_saved])/[ProForma!shares]"}, PRICE),
    row("accretion_no_synergies", "Accretion (dilution)", "ratio", against_alone("eps_no_synergies"), PERCENT, True),
    heading("Operating cash flow per share"),
    row("cash_flow_alone", "Rogers alone", "CAD per share", {AFTER: "=[Rogers!cfo]/[Rogers!shares]"}, PRICE),
    row("cash_flow_merged", "Merged company", "CAD per share", {AFTER: "=[ProForma!cfo]/[ProForma!shares]"}, PRICE),
    row("accretion_cash_flow", "Accretion (dilution)", "ratio", {AFTER: "=[cash_flow_merged]/[cash_flow_alone]-1"},
        PERCENT, True),
]

PERPETUITY = "/[DCF!$wacc]*SQRT(1+[DCF!$wacc])/(1+[DCF!$wacc])^[DCF!year_number@2027E]"
RETURNS = [
    heading("Value of the synergies, at closing"),
    row("savings_after_tax", "Synergies, after tax", M, {AFTER: "=[ProForma!synergies]*(1-[as:general.tax_rate])"}),
    row("integration_after_tax", "Integration costs, after tax", M,
        {AFTER: "=[ProForma!integration]*(1-[as:general.tax_rate])"}),
    one("pv_savings", "Present value of the synergies, 2022E to 2027E", M,
        "=SUMPRODUCT([savings_after_tax@2022E:2027E],[DCF!discount_factor@2022E:2027E])"),
    one("pv_savings_after", "Present value after 2027, with no growth", M,
        f"=[ProForma!$run_rate]*(1-[as:general.tax_rate]){PERPETUITY}"),
    one("value_savings", "Value of the synergies before integration costs", M, "=[$pv_savings]+[$pv_savings_after]",
        total=True),
    one("value_integration", "Value of the integration costs", M,
        "=SUMPRODUCT([integration_after_tax@2022E:2027E],[DCF!discount_factor@2022E:2027E])"),
    one("value_synergies", "Value of the synergies", M, "=[$value_savings]+[$value_integration]", total=True),
    heading("What Rogers gets, less what it pays: growth method"),
    one("shaw_value", "Shaw alone, DCF enterprise value", M, "=[DCF!$ev_growth]"),
    one("plus_synergies", "Value of the synergies", M, "=[$value_synergies]"),
    one("less_ev_paid", "Less enterprise value paid", M, "=-[Deal!$ev_paid_closing]"),
    one("less_fees", "Less fees", M, "=-[Deal!$fees]"),
    one("net_value", "Net value to Rogers, growth method", M, "=SUM([$shaw_value]:[$less_fees])", total=True),
    one("shaw_value_multiple", "Shaw alone with the multiple method", M, "=[DCF!$ev_multiple]"),
    one("net_value_multiple", "Net value to Rogers, multiple method", M,
        "=[$shaw_value_multiple]+SUM([$plus_synergies]:[$less_fees])", total=True),
    heading("Synergies needed to break even, with the live scenario's integration bill held fixed"),
    row("unit_savings", "After tax, for each $1 of yearly run-rate", "CAD",
        {AFTER: "=[ProForma!phase_in]*(1-[as:general.tax_rate])"}, PRICE),
    one("value_per_dollar", "Value of each $1 of yearly run-rate, before integration costs", "CAD",
        f"=SUMPRODUCT([unit_savings@2022E:2027E],[DCF!discount_factor@2022E:2027E])"
        f"+(1-[as:general.tax_rate]){PERPETUITY}", PRICE),
    one("synergies_needed", "Yearly run-rate at which net value is 0, growth method", "CAD millions per year",
        "=-([$shaw_value]+[$less_ev_paid]+[$less_fees]+[$value_integration])/[$value_per_dollar]", total=True,
        note="The net value grid on Sensitivity scales the bill with the run-rate, so it crosses 0 elsewhere"),
    one("synergies_needed_multiple", "The same, multiple method", "CAD millions per year",
        "=-([$shaw_value_multiple]+[$less_ev_paid]+[$less_fees]+[$value_integration])/[$value_per_dollar]", total=True),
    heading("Investment promised in the release: the cost if all of it were new, left out of net value"),
    row("extra_investment", "5G, the connectivity fund and the additional investment", M,
        {AFTER: "=IF([DCF!year_number]<=[as:deal.extra_investment_years],([fact:Deal.promise_5g_investment.2021-03-15]"
                "+[fact:Deal.promise_rural_fund.2021-03-15]+[fact:Deal.promise_extra_investment.2021-03-15])"
                "/[as:deal.extra_investment_years],0)"}),
    one("extra_investment_cost", "Present value at closing, before any tax saving", M,
        "=SUMPRODUCT([extra_investment@2022E:2027E],[DCF!discount_factor@2022E:2027E])", total=True),
    heading("Return on the deal"),
    row("nopat", "Shaw operating profit with synergies, after tax", M,
        {AFTER: "=([Shaw!ebitda]+[Shaw!depreciation]+[ProForma!synergies])*(1-[as:general.tax_rate])"}),
    row("integration_so_far", "Integration costs so far", M,
        {"2021E": 0, AFTER: "=[integration_so_far@-1]-[ProForma!integration]"}),
    row("invested_capital", "Enterprise value paid, fees and integration costs so far", M,
        {AFTER: "=[Deal!$ev_paid_closing]+[Deal!$fees]+[integration_so_far]"}),
    row("return_on_deal", "Return on the deal", "ratio", {AFTER: "=[nopat]/[invested_capital]"}, PERCENT, True),
    row("cost_of_capital", "Cost of capital", "ratio", {AFTER: "=[DCF!$wacc]"}, PERCENT),
]

SCENARIO_OUTPUTS = [
    ("accretion_2022E", "[Accretion!accretion@2022E]", PERCENT), ("accretion_2023E", "[Accretion!accretion@2023E]", PERCENT),
    ("accretion_2024E", "[Accretion!accretion@2024E]", PERCENT),
    ("leverage_closing", "[ProForma!$leverage_closing]", MULTIPLE), ("leverage_2024E", "[ProForma!leverage@2024E]", MULTIPLE),
    ("net_value", "[Returns!$net_value]", MONEY),
    ("net_value_multiple", "[Returns!$net_value_multiple]", MONEY), ("return_2024E", "[Returns!return_on_deal@2024E]", PERCENT),
    ("cost_of_capital", "[DCF!$wacc]", PERCENT),
    ("largest_balance_error", "MAX([Checks!balance_rogers@=C]:[Checks!balance_merged@=C])", ERROR),
]
SCENARIO_HEADER = 8  # ids; the live scenario is the row below, then one row per scenario


def largest(sheet, first, last, span):
    start, end = span.split(":")
    cells = f"[{sheet}!{first}@{start}]:[{sheet}!{last}@{end}]"
    return f"=MAX(MAX({cells}),-MIN({cells}))"


def merged_gap(line, less=""):
    """Every year's merged line less Rogers and Shaw, all signs counted."""
    span = "@2022E:2027E"
    less = f"-[ProForma!{less}{span}]" if less else ""
    return f"=SUMPRODUCT(ABS([ProForma!{line}{span}]{less}-[Rogers!{line}{span}]-[Shaw!{line}{span}]))"


NEXT, OPENING = "@2022E:2027E", "@2021E:2026E"  # the forecast years, and the year before each
RATE, KEEP = "[DCF!$wacc]", "(1-[as:general.tax_rate])"
COMMON = f"([fact:Shaw.class_a_shares.2021-03-12]+[fact:Shaw.class_b_shares.2021-03-12])/{MILLION}"
PRICE_PAID = f"[Deal!$offer_price]*{COMMON}"  # the family's cash and shares are worth the offer price too
SHAW_NET_DEBT = "([ProForma!closing_debt@=E]+[ProForma!closing_leases@=E]-[ProForma!closing_cash@=E])"
SHARES_ALONE = "[fact:Rogers.weighted_shares_basic.FY2020]"
SHARES_MERGED = f"({SHARES_ALONE}+[fact:Deal.family_rogers_shares.2021-03-13]/{MILLION})"


def npv(flows, last):
    """Excel's own functions, instead of the discount factors: yearly flows at mid-year, then a value at the end of 2027."""
    return f"(NPV({RATE},{flows})*SQRT(1+{RATE})+PV({RATE},COLUMNS({flows}),0,-({last})))"


def outside(limit, *rates):
    """How many of the rates are below 0 or above the limit."""
    return "=" + "+".join(f"({r}<0)+({r}>[as:{limit}])" for r in rates)


def valuation_checks():
    growth, flows = "[DCF!$growth]", f"[Shaw!free_cash_flow{NEXT}]"
    year_2028 = (f"((1+{growth})*([Shaw!free_cash_flow@2027E]-[Shaw!capex@2027E]+[Shaw!new_leases@2027E]"
                 f"+[Shaw!depreciation@2027E])-{growth}*[Shaw!fixed_assets@2027E])")
    multiples = ",".join(f"AVERAGE([fact:{bank}.terminal_multiple_low.{day}],[fact:{bank}.terminal_multiple_high.{day}])"
                         for bank, day in (("CIBC", "2021-03-12"), ("TD", "2021-03-13")))
    parts = "+[Returns!$value_savings]+[Returns!$value_integration]-[Deal!$ev_paid_closing]"
    fees = f"-[as:deal.fees_share]*{PRICE_PAID}"
    needed = f"-([ProForma!$run_rate]-[Returns!$synergies_needed{{0}}])*{KEEP}*{{1}}"
    per_dollar = npv(f"[ProForma!phase_in{NEXT}]", f"SQRT(1+{RATE})/{RATE}")
    gap = "ABS([Returns!$net_value{0}]" + needed.replace("{1}", per_dollar) + ")"
    return [
        ("rates_used", "Cost of capital and growth less the banks' average, the scenario and the adders (hundredths of a point)",
         (f"=(ABS({RATE}-([DCF!$wacc_cibc]+[DCF!$wacc_td])/COUNT([DCF!$wacc_cibc],[DCF!$wacc_td])-[lever:cost_of_capital_add]"
          f"-[Sensitivity!$adder_cost_of_capital])+ABS({growth}-[as:dcf.terminal_growth]-[lever:growth_add]"
          "-[Sensitivity!$adder_growth]))*100*100")),
        ("ev_growth", "Shaw's value by growth, less Excel's NPV of the cash flows on Shaw and of a full 2028",
         f"=[DCF!$ev_growth]-{npv(flows, f'{year_2028}/({RATE}-{growth})*SQRT(1+{RATE})')}"),
        ("ev_multiple", "Shaw's value by multiple, less Excel's NPV of the same cash flows",
         f"=[DCF!$ev_multiple]-{npv(flows, f'AVERAGE({multiples})*[Shaw!fcf_ebitda@2027E]')}"),
        ("value_per_share", "Shaw's value per share, less the offer price moved by the gap in enterprise value (both methods)",
         "=" + "+".join(f"ABS([DCF!$value_per_share{m}]-[Deal!$offer_price]-([DCF!$ev_{e}]-[Deal!$ev_paid_closing])"
                        "/[DCF!$diluted_shares])" for m, e in (("", "growth"), ("_multiple", "multiple")))),
        ("ev_paid_closing", "Enterprise value paid at closing, less the price of all shares and Shaw's column at closing",
         (f"=[Deal!$ev_paid_closing]-({PRICE_PAID}+[Deal!$options_cost]+[Deal!$preferred_redemption]+{SHAW_NET_DEBT})")),
        ("synergy_value", "Value of the synergies, less Excel's NPV of the lines on ProForma",
         (f"=[Returns!$value_synergies]-{KEEP}*({npv(f'[ProForma!synergies{NEXT}]', f'[ProForma!$run_rate]/{RATE}*SQRT(1+{RATE})')}"
          f"+{npv(f'[ProForma!integration{NEXT}]', '0')})")),
        ("net_value", "Net value by growth, less its parts", f"=[Returns!$net_value]-([DCF!$ev_growth]{parts}{fees})"),
        ("net_value_multiple", "Net value by multiple, less its parts",
         f"=[Returns!$net_value_multiple]-([DCF!$ev_multiple]{parts}{fees})"),
        ("break_even", "Net value, less what is lost when the run-rate falls to break-even (both methods)",
         f"={gap.replace('{0}', '')}+{gap.replace('{0}', '_multiple')}"),
    ]


def merged_checks():
    interest = (f"([ProForma!debt{OPENING}]-[ProForma!debt_shaw{OPENING}]-[ProForma!debt_deal{OPENING}])*[as:rogers.debt_rate]"
                f"+[ProForma!debt_shaw{OPENING}]*[as:shaw.debt_rate]"
                f"+[ProForma!debt_deal{OPENING}]*([as:deal.debt_rate]+[lever:deal_debt_rate_add]+[Sensitivity!$adder_debt_rate])"
                f"+[Rogers!leases{OPENING}]*[as:rogers.lease_rate]+[Shaw!leases{OPENING}]*[as:shaw.lease_rate]")
    net_assets = ("[ProForma!closing_total_assets@=E]-[ProForma!closing_goodwill@=E]"
                  "-SUM([ProForma!closing_debt@=E]:[ProForma!closing_deferred_tax@=E])-[Deal!$preferred_redemption]")
    return [
        ("goodwill", "Goodwill added at closing, less the price above Shaw's net assets on the closing balance sheet",
         (f"=[ProForma!closing_goodwill@=G]-[ProForma!closing_goodwill@=D]-({PRICE_PAID}+[Deal!$options_cost]-({net_assets}"
          f"+[as:deal.customer_relationships_share]*{PRICE_PAID}*{KEEP}))")),
        ("merged_interest", "Merged interest, less opening balances times the input rates, all years",
         f"=SUMPRODUCT(ABS([ProForma!interest{NEXT}]+{interest}))"),
        ("merged_shares", "Merged shares, less Rogers' FY2020 count and the shares in the agreement, all years",
         f"=SUMPRODUCT(ABS([ProForma!shares{NEXT}]-{SHARES_MERGED}))"),
        ("merged_eps", "Earnings per share, Rogers alone and merged, less net income over those counts, all years",
         (f"=SUMPRODUCT(ABS([Accretion!eps_merged{NEXT}]-[ProForma!net_income{NEXT}]/{SHARES_MERGED})"
          f"+ABS([Accretion!eps_alone{NEXT}]-[Rogers!net_income{NEXT}]/{SHARES_ALONE}))")),
        ("accretion", "Accretion, less the change in net income over the change in shares, all years (points)",
         (f"=SUMPRODUCT(ABS(1+[Accretion!accretion{NEXT}]-[ProForma!net_income{NEXT}]/[Rogers!net_income{NEXT}]"
          f"*{SHARES_ALONE}/{SHARES_MERGED}))*100")),
    ]


def input_checks(yearly):
    def margin(name):
        return (f"=SUMPRODUCT((ABS([{name}!ebitda@2021E:2027E]/[{name}!revenue@2021E:2027E]"
                f"-[{name}!ebitda@2020A]/[{name}!revenue@2020A])>[as:check.margin_band])*1)")

    banks = [("CIBC", "2021-03-12"), ("TD", "2021-03-13")]
    rates = [f"[as:{n}.{kind}_rate]" for n in ("rogers", "shaw") for kind in ("debt", "lease")]
    rates += ["[as:deal.debt_rate]", "[ProForma!$deal_debt_rate]"]
    rates += [f"[fact:{bank}.{line}.{day}]" for bank, day in banks for line in ("risk_free_rate", "cost_of_debt_pretax")]
    book_debt = "([fact:Shaw.long_term_debt.FY2020]+[fact:Shaw.long_term_debt_current.FY2020])"
    fair, bank_rate = "[fact:Shaw.long_term_debt_fair_value.FY2020]", \
        "AVERAGE([fact:CIBC.cost_of_debt_pretax.2021-03-12],[fact:TD.cost_of_debt_pretax.2021-03-13])"
    return [
        ("limit_tax", "Tax rates below 0 or above the limit on Inputs, counted",
         outside("check.tax_limit", "[as:general.tax_rate]", *(f"[fact:{b}.tax_rate.{day}]" for b, day in banks)), 0),
        ("limit_interest", "Interest rates below 0 or above the limit on Inputs, counted",
         outside("check.interest_limit", *rates), 0),
        ("limit_margin_rogers", "Forecast years with Rogers' EBITDA margin too far from FY2020, counted", margin("Rogers"), 0),
        ("limit_margin_shaw", "Forecast years with Shaw's EBITDA margin too far from FY2020, counted", margin("Shaw"), 0),
        ("limit_phase_in", "Synergy phase-in: years that fall, a start below 0, or an end that isn't 1",
         ("=SUMPRODUCT(([ProForma!phase_in@2023E:2027E]<[ProForma!phase_in@2022E:2026E])*1)+([ProForma!phase_in@2022E]<0)"
          "+ABS([ProForma!phase_in@2027E]-1)+ABS(INDEX([list:synergy.phase_in],ROWS([list:synergy.phase_in]))-1)")),
        ("limit_integration", "Integration timing, on Inputs and on ProForma, less 1",
         f"=ABS(SUM([list:synergy.integration_timing])-1)+ABS(SUM([ProForma!integration_timing{NEXT}])-1)"),
        ("limit_years", "Yearly assumptions without exactly one input for a forecast year, counted",
         "=SUMPRODUCT(" + "+".join(f"ABS([count:{i}]-1)" for i in yearly) + ")", 0),
        ("limit_fair_value", "Fair value of Shaw's debt outside its limits: book value, and its interest for ever at the banks' rate",
         f"={fair}-MEDIAN({fair},{book_debt},{book_debt}*[as:shaw.debt_rate]/{bank_rate})"),
    ]


def check_rows(scenario_count, yearly):
    """id, description, formula, and a tolerance if it isn't 0.001. A check never repeats the formula it tests."""
    first, last = SCENARIO_HEADER + 2, SCENARIO_HEADER + 1 + scenario_count
    col = {name: get_column_letter(3 + i) for i, (name, _, _) in enumerate(SCENARIO_OUTPUTS)}
    errors = f"Scenarios!${col['largest_balance_error']}${first}:${col['largest_balance_error']}${last}"
    def table_gap(name):
        c = f"${col[name]}$"
        return f"ABS(INDEX(Scenarios!{c}{first}:{c}{last},[Scenarios!$selector])-[Returns!${name}])"

    return [
        ("balance_rogers", "Rogers' balance sheet: largest gap in any year",
         largest("Rogers", "balance_check", "balance_check", ALL)),
        ("balance_shaw", "Shaw's balance sheet: largest gap in any year",
         largest("Shaw", "balance_check", "balance_check", ALL)),
        ("balance_closing", "Closing balance sheet: largest gap in any column",
         largest("ProForma", "closing_balance_check", "closing_balance_check", "2019A:2022E")),
        ("balance_merged", "Merged balance sheet: largest gap in any year",
         largest("ProForma", "balance_check", "balance_check", FCST)),
        ("balance_scenarios", "Largest balance gap over all scenarios", f"=MAX({errors})"),
        ("cash_rogers", "Rogers' closing cash against its cash flow", largest("Rogers", "cash_check", "cash_check", FCST)),
        ("cash_shaw", "Shaw's closing cash against its cash flow", largest("Shaw", "cash_check", "cash_check", FCST)),
        ("cash_merged", "Merged closing cash against its cash flow",
         largest("ProForma", "cash_check", "cash_check", AFTER)),
        ("sources_uses", "Sources less uses of money", "=[Deal!$total_sources]-[Deal!$total_uses]"),
        ("new_debt", "New debt, less the enterprise value paid, fees, Shaw's own net debt and the family's shares",
         f"=[Deal!$new_debt]-([Deal!$ev_paid_closing]+[Deal!$fees]-{SHAW_NET_DEBT}-[Deal!$share_value])"),
        ("family_shares", "Family shares at the exchange ratio, less the Rogers shares in the agreement (millions)",
         "=[Deal!$family_shares]*[Deal!$exchange_ratio]-[Deal!$new_shares]"),
        ("history_rogers", "Rogers' grouped history against printed totals",
         largest("Rogers", "printed_ebitda", "printed_total_liabilities_equity", HIST)),
        ("history_shaw", "Shaw's grouped history against printed totals",
         largest("Shaw", "printed_revenue", "printed_total_liabilities_equity", HIST)),
        ("eps_printed", "Rogers' earnings per share against the printed figure (cents)",
         largest("Rogers", "printed_eps", "printed_eps", HIST)),
        ("leverage_printed", "Rogers' leverage, to one decimal, against the printed figure",
         largest("Rogers", "printed_leverage", "printed_leverage", HIST)),
        ("wacc_cibc_printed", "Rebuilt cost of capital less CIBC's rounded figure",
         "=[DCF!$wacc_cibc]-[fact:CIBC.wacc.2021-03-12]"),
        ("wacc_td_printed", "Rebuilt cost of capital less TD's rounded figure",
         "=[DCF!$wacc_td]-[fact:TD.wacc.2021-03-13]"),
        ("no_synergy_path", "Earnings per share without synergies: formula against a full run of the model",
         "=SUMPRODUCT(ABS([Accretion!eps_no_synergies@2022E:2027E]-[Sensitivity!no_synergy_eps@2019A:2024E]))"),
        ("scenario_table", "Net value by both methods in the scenario table, less the live model",
         f"={table_gap('net_value')}+{table_gap('net_value_multiple')}"),
        ("rate_growth_gap", "Cost of capital less growth after 2027 (here the value must be at least the tolerance)",
         "=[DCF!$wacc]-[DCF!$growth]", "=[as:check.rate_growth_gap]"),
        ("buybacks", "Shaw's equity in 2021E less profit, dividends and the shares gone since August 2020 at their price",
         ("=[Shaw!equity@2021E]-[Shaw!equity@2020A]-[Shaw!net_income@2021E]-[Shaw!dividends@2021E]"
          "+([fact:Shaw.class_a_shares.FY2020]+[fact:Shaw.class_b_shares.FY2020]"
          "-[fact:Shaw.class_a_shares.2021-03-12]-[fact:Shaw.class_b_shares.2021-03-12])"
          f"/{MILLION}*[as:shaw.buyback_price]")),
        ("adders_at_zero", "The four sensitivity adders, which must rest at 0",
         "=SUMPRODUCT(ABS([Sensitivity!$adder_cost_of_capital]:[Sensitivity!$adder_debt_rate]))", 0),
        ("ev_paid_release", "Enterprise value paid less the release's rounded figure: fails on purpose if the offer price moves by more than about a dollar",
         "=[Deal!$ev_paid]-[fact:Deal.transaction_value_approx.2021-03-15]", "=[as:check.transaction_value_tolerance]"),
        ("merged_revenue", "Merged revenue less Rogers and Shaw, all years", merged_gap("revenue")),
        ("merged_ebitda", "Merged EBITDA without synergies less Rogers and Shaw, all years",
         merged_gap("ebitda", "synergies")),
        ("merged_capex", "Merged capital spending less Rogers and Shaw, all years", merged_gap("capex")),
        ("merged_depreciation", "Merged depreciation less Rogers and Shaw, all years", merged_gap("depreciation")),
        *valuation_checks(),
        *merged_checks(),
        *input_checks(yearly),
    ]


# ---------------------------------------------------------------- writing

# later, title, page and period: the final workbook's figures on Results, and where each was printed.
REFERENCES = ("fact", "as", "list", "lever", "later", "title", "page", "period")


class Book:
    def __init__(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.at = {}       # (sheet, row id) -> row number
        self.inputs = {}   # "fact:...", "as:...", "list:...", "lever:..." -> absolute reference on Inputs
        self.pending = []  # formulas wait until every row has its place

    def sheet(self, name, title, subtitle, widths, freeze):
        ws = self.wb.create_sheet(name)
        ws["A1"], ws["A2"] = title, subtitle
        ws["A1"].font = Font(name="Arial", size=14, bold=True)
        ws["A2"].font = Font(name="Arial", size=9, color="595959")
        for i, width in enumerate(widths):
            ws.column_dimensions[get_column_letter(i + 1)].width = width
        ws.freeze_panes = freeze
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_LETTER
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, int(name in ("Cover", "DCF", "Sensitivity", "Checks"))
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:4"
        ws.oddFooter.left.text, ws.oddFooter.right.text = "&A", "Page &P of &N"
        return ws

    def put(self, ws, ref, value, fmt=None, bold=False, color=None, wrap=False, align=None, indent=0):
        cell = ws[ref]
        if isinstance(value, str) and value.startswith("="):
            self.pending.append((ws, ref, value, color))
        else:
            cell.value = value
        cell.font = Font(name="Arial", size=9, bold=bold, color=color or BLACK)
        if fmt:
            cell.number_format = fmt
        cell.alignment = Alignment(wrap_text=wrap, horizontal="left" if indent else align, vertical="top", indent=indent)
        return cell

    def header(self, ws, line, values, start=1):
        for i, value in enumerate(values):
            cell = self.put(ws, f"{get_column_letter(start + i)}{line}", value, bold=True, wrap=True,
                            align="left" if start + i < 4 and start == 1 else "right")
            cell.fill, cell.border = GREY, Border(bottom=THIN)

    def rows(self, ws, specs, headers):
        """Place the rows of one calculation sheet from row 5 down."""
        self.header(ws, 4, ["Row id", "", "Unit", *headers])
        for line, spec in enumerate(specs, FIRST_ROW):
            if spec["id"] is None:
                self.put(ws, f"B{line}", spec["label"], bold=True)
                for i in range(1, 4 + len(headers)):
                    ws.cell(line, i).border = Border(bottom=THIN)
                for i, text in enumerate(spec["columns"]):
                    self.put(ws, f"{get_column_letter(4 + i)}{line}", text, bold=True, align="right")
                continue
            assert (ws.title, spec["id"]) not in self.at, f"{ws.title}: {spec['id']} twice"
            self.at[ws.title, spec["id"]] = line
            self.put(ws, f"A{line}", spec["id"], color="808080")
            self.put(ws, f"B{line}", spec["label"], bold=spec["total"])
            self.put(ws, f"C{line}", spec["unit"], color="808080")
            for span, formula in spec["cells"].items():
                start, _, end = span.partition(":")
                for year in YEARS[YEARS.index(start):YEARS.index(end or start) + 1]:
                    cell = self.put(ws, f"{COLUMN[year]}{line}", formula, spec["fmt"], spec["total"])
                    if spec["total"]:
                        cell.border = Border(top=THIN)
            if spec["note"]:
                self.put(ws, f"E{line}", spec["note"], color="808080", indent=1)

    def resolve(self, sheet, ref, text):
        column = re.match(r"[A-Z]+", ref)[0]
        year = YEARS[ord(column) - ord("D")] if "D" <= column <= "L" else ""

        def one_reference(match):
            token = match[1]
            kind, _, name = token.partition(":")
            if kind in REFERENCES:
                return self.inputs[f"{kind}:{name.replace('#', year[:4])}"]
            if kind == "series":
                ids, periods, values = self.inputs["columns"]
                return f'SUMIFS({values},{ids},"{name}",{periods},{column}$4)'
            if kind == "count":
                ids, periods, values = self.inputs["columns"]
                return f'COUNTIFS({ids},"{name}",{periods},Rogers!$F$4:$L$4,{values},"<>")'
            place, _, move = token.partition("@")
            other, _, name = place.rpartition("!")
            line = self.at[other or sheet, name.lstrip("$")]
            prefix = f"{other}!" if other and other != sheet else ""
            if name.startswith("$"):
                return f"{prefix}$D${line}"
            if move.startswith("="):
                return f"{prefix}${move[1:]}${line}"
            if move == "-1":
                return f"{prefix}{get_column_letter(ord(column) - ord('A'))}{line}"
            if ":" in move:
                return prefix + ":".join(f"${COLUMN[y]}${line}" for y in move.split(":"))
            return f"{prefix}${COLUMN[move]}${line}" if move else f"{prefix}{column}{line}"

        text = re.sub(r"\[([^\]]+)\]", one_reference, text)
        # Sheet!A1:Sheet!B1 -> Sheet!A1:B1
        return re.sub(r"(\w+!)(\$?[A-Z]+\$?\d+):\1", r"\1\2:", text)

    def finish(self):
        self.wb.calculation.fullCalcOnLoad = True
        for ws, ref, text, color in self.pending:
            formula = self.resolve(ws.title, ref, text)
            ws[ref].value = formula
            if color is None:
                font = ws[ref].font
                ws[ref].font = Font(name="Arial", size=font.size, bold=font.bold, color=GREEN if "!" in formula else BLACK)


def ratio_formula(book, item):
    def side(text):
        parts = re.findall(r"([+-]?)([A-Za-z]+\.\w+\.\w+)", text)
        return "".join((sign or "+") + f"[fact:{i}]" for sign, i in parts).lstrip("+")

    top = side(item["numerator"])
    return f"=({top})/({side(item['denominator'])})" if item["denominator"] else f"={top}"


def write_inputs(book, facts, assumptions, scenarios, sources):
    ws = book.sheet("Inputs", "Inputs", "Every typed number in this workbook. Blue: typed. Black: worked out from the facts "
                    "below. Scenarios first, then assumptions, then facts with their page.",
                    [46, 44, 24, 15, 13, 13, 13, 13, 13, 13, 13], "C4")
    ws.print_title_rows = "1:2"
    line = 4
    last = get_column_letter(4 + len(scenarios))
    book.header(ws, line, ["Scenarios", "", "Unit", "Live", *(s["name"] for s in scenarios)])
    ws.row_dimensions[line].height = 26
    levers = [("number", "Scenario number", "number", WHOLE),
              ("synergy_multiple", "Synergies, times the assumption", "multiple", "0.00"),
              ("synergy_delay_years", "Synergies and integration costs start later by", "years", WHOLE),
              ("growth_add", "Added to revenue growth of both companies, every year", "ratio", PERCENT),
              ("margin_add", "Added to EBITDA margins of both companies, every year", "ratio", PERCENT),
              ("deal_debt_rate_add", "Added to the interest rate on deal debt", "ratio", PERCENT),
              ("cost_of_capital_add", "Added to the cost of capital", "ratio", PERCENT),
              ("integration_multiple", "Integration costs, times the assumption", "multiple", "0.00")]
    numbers = f"$E${line + 1}:${last}${line + 1}"
    for lever, label, unit, fmt in levers:
        line += 1
        for column, value in (("A", f"scenario.{lever}"), ("B", label), ("C", unit)):
            book.put(ws, f"{column}{line}", value, color=None if column == "B" else "808080")
        book.put(ws, f"D{line}", f"=INDEX($E${line}:${last}${line},MATCH([Scenarios!$selector],{numbers},0))", fmt, True)
        book.inputs[f"lever:{lever}"] = f"Inputs!$D${line}"
        for i, scenario in enumerate(scenarios):
            cell = book.put(ws, f"{get_column_letter(5 + i)}{line}", number(scenario[lever]), fmt, color=BLUE)
            book.inputs[f"scenario:{i}:{lever}"] = f"Inputs!${cell.column_letter}${line}"
    line += 1
    book.put(ws, f"B{line}", "What it means")
    ws.row_dimensions[line].height = 88
    for i, scenario in enumerate(scenarios):
        ref = f"{get_column_letter(5 + i)}{line}"
        book.put(ws, ref, scenario["description"], wrap=True).font = Font(name="Arial", size=8, color="595959")

    line += 2
    book.header(ws, line, ["Assumptions", "", "Unit", "Value", "Period", "Reason", "", "", "", "", ""])
    ws[f"F{line}"].alignment = Alignment(vertical="top", horizontal="left", indent=1)
    start, seen = line + 1, {}
    for item in assumptions:
        line += 1
        if item["unit"] == "ratio":
            fmt = show_zero(PERCENT2)
        elif item["unit"] in ("CAD per share", "multiple"):
            fmt = "0.000" if item["unit"] == "CAD per share" else MULTIPLE
        else:
            fmt = "#,##0"
        book.put(ws, f"A{line}", item["id"], color="808080")
        book.put(ws, f"B{line}", words(item["id"].replace(".", ": ")))
        book.put(ws, f"C{line}", item["unit"], color="808080")
        cell = book.put(ws, f"D{line}", number(item["value"]) if item["value"] else ratio_formula(book, item), fmt,
                        color=BLUE if item["value"] else BLACK)
        if item["value"] and item["reason"].startswith("Judgement"):
            cell.fill = YELLOW
        book.put(ws, f"E{line}", item["period"], align="right")
        # The reason is printed once for a run of years.
        if seen.get(item["id"], (None, None))[1] is None:
            book.put(ws, f"F{line}", item["reason"], wrap=True, indent=1)
            ws.merge_cells(f"F{line}:K{line}")
            ws.row_dimensions[line].height = 12.5 * (1 + len(item["reason"]) // 95)
        first = seen.get(item["id"], (line, None))[0]
        seen[item["id"]] = (first, item["reason"])
        if item["period"] == "all":
            book.inputs[f"as:{item['id']}"] = f"Inputs!$D${line}"
        book.inputs[f"list:{item['id']}"] = f"Inputs!$D${first}:$D${line}"
    book.inputs["columns"] = [f"Inputs!${c}${start}:${c}${line}" for c in "AED"]
    line += 1
    book.put(ws, f"B{line}", "Yellow: our judgement, with no document behind it", color="595959").fill = YELLOW

    line += 2
    book.header(ws, line, ["Facts", "", "Unit", "Value", "Period", "PDF page", "Printed page", "Link", "Document", "", ""])
    ws[f"I{line}"].alignment = Alignment(vertical="top", horizontal="left", indent=1)
    documents = {s["doc_id"]: s for s in sources}
    for fact in facts:
        line += 1
        document, value = documents[fact["doc_id"]], number(fact["value"])
        is_pdf = document["file"].endswith(".pdf")
        book.put(ws, f"A{line}", fact_id(fact), color="808080")
        book.put(ws, f"B{line}", f"{fact['entity']}: {words(fact['line'])}")
        book.put(ws, f"C{line}", fact["unit"], color="808080")
        book.put(ws, f"D{line}", value, fact_format(fact["line"], fact["unit"], value), color=BLUE)
        book.put(ws, f"E{line}", fact["period"], align="right")
        book.put(ws, f"F{line}", int(fact["pdf_page"]) if is_pdf else "web page", align="right")
        printed = fact["printed_page"]
        book.put(ws, f"G{line}", int(printed) if printed.isdigit() else printed, align="right")
        link = book.put(ws, f"H{line}", "Open", align="right")
        link.hyperlink = document["url"] + (f"#page={fact['pdf_page']}" if is_pdf else "")
        link.font = Font(name="Arial", size=9, color=BLUE, underline="single")
        # CIBC's and TD's opinions have a long title: two lines.
        book.put(ws, f"I{line}", document["title"], wrap=True, indent=1)
        ws.merge_cells(f"I{line}:K{line}")
        ws.row_dimensions[line].height = 12.5 * (1 + len(document["title"]) // 44)
        book.inputs[f"fact:{fact_id(fact)}"] = f"Inputs!$D${line}"

    line += 2
    book.header(ws, line, ["Documents", "Title", "Published", "Address", *[""] * 7])
    ws[f"D{line}"].alignment = Alignment(vertical="top", horizontal="left")
    for document in sources:
        if any(f["doc_id"] == document["doc_id"] for f in facts):
            line += 1
            book.put(ws, f"A{line}", document["doc_id"], color="808080")
            book.put(ws, f"B{line}", document["title"], wrap=True)
            ws.row_dimensions[line].height = 12.5 * (1 + len(document["title"]) // 48)
            book.put(ws, f"C{line}", document["published"])
            book.put(ws, f"D{line}", document["url"], wrap=True)
            ws.merge_cells(f"D{line}:K{line}")
            ws.row_dimensions[line].height = max(ws.row_dimensions[line].height,
                                                 12.5 * (1 + len(document["url"]) // 105))


ADDERS = [
    ("adder_cost_of_capital", "Added to the cost of capital", "ratio", PERCENT2),
    ("adder_growth", "Added to growth after 2027", "ratio", PERCENT2),
    ("adder_synergies", "Added to the yearly synergy run-rate", "CAD millions per year", MONEY),
    ("adder_debt_rate", "Added to the interest rate on deal debt", "ratio", PERCENT2),
]


def write_sensitivity(book, scenarios):
    ws = book.sheet("Sensitivity", "Sensitivity", "Excel data tables on the live scenario. Each table feeds its steps through "
                    "the adders below; leave the adders at 0.", [30, 44, 22, *[13] * 6], "A5")
    higher_rates = max(range(len(scenarios)), key=lambda i: number(scenarios[i]["deal_debt_rate_add"]))
    steps = [
        ("step_cost_of_capital", "Step: half the width of CIBC's range", "ratio",
         "=AVERAGE(0,[fact:CIBC.wacc_high.2021-03-12]-[fact:CIBC.wacc_low.2021-03-12])", PERCENT2),
        ("step_growth", "Step: gap between Shaw's own two growth rates", "ratio",
         "=[fact:Shaw.terminal_growth_wireless.FY2020]-[fact:Shaw.terminal_growth_cable.FY2020]", PERCENT2),
        ("step_synergies", "Step: half the promised run-rate", "CAD millions per year",
         "=AVERAGE(0,[as:synergy.run_rate])", MONEY),
        ("step_debt_rate", "Step: half the rise in the higher-rates scenario", "ratio",
         f"=AVERAGE(0,{book.inputs[f'scenario:{higher_rates}:deal_debt_rate_add']})", PERCENT2),
    ]
    book.rows(ws, [heading("Adders, 0 at rest"), *(one(i, label, unit, 0, fmt) for i, label, unit, fmt in ADDERS),
                   heading("Steps in the tables, taken from the inputs"), *(one(*s) for s in steps)], ["Value", *[""] * 5])
    for adder, *_ in ADDERS:
        cell = ws[f"D{book.at['Sensitivity', adder]}"]
        cell.font, cell.fill = Font(name="Arial", size=9, color=BLUE), YELLOW

    def level(axis):
        return {"cost_of_capital": "[DCF!$wacc]", "growth": "[DCF!$growth]", "synergies": "[ProForma!$run_rate]",
                "debt_rate": "[ProForma!$deal_debt_rate]"}[axis] + f"-[$adder_{axis}]"

    def table(top, name, title, output, fmt, down, across):
        """Steps run down column C and along the row under the title; labels show the level each step gives."""
        (down, down_label, down_fmt), (across, across_label, across_fmt) = down, across
        book.put(ws, f"B{top}", title, bold=True)
        for i in range(1, 9):
            ws.cell(top, i).border = Border(bottom=THIN)
        book.put(ws, f"B{top + 1}", f"Across: {across_label}", color="595959")
        book.put(ws, f"B{top + 2}", f"Down: {down_label}", color="595959")
        book.put(ws, f"C{top + 1}", "Level", align="right", color="595959")
        book.put(ws, f"C{top + 2}", f"={output}", fmt, bold=True)
        book.at["Sensitivity", f"{name}_step"] = top + 2
        for i, column in enumerate("DEFGH"):
            left, right = chr(ord(column) - 1), chr(ord(column) + 1)
            step = 0 if i == 2 else f"={right}{top + 2}-[$step_{across}]" if i < 2 else f"={left}{top + 2}+[$step_{across}]"
            book.put(ws, f"{column}{top + 1}", f"={level(across)}+{column}{top + 2}", show_zero(across_fmt), bold=True)
            book.put(ws, f"{column}{top + 2}", step, across_fmt, color="808080").border = Border(bottom=THIN)
            line = top + 3 + i
            step = 0 if i == 2 else f"=C{line + 1}-[$step_{down}]" if i < 2 else f"=C{line - 1}+[$step_{down}]"
            book.put(ws, f"A{line}", f"{name}_{i + 1}", color="808080")
            book.put(ws, f"B{line}", f"={level(down)}+C{line}", show_zero(down_fmt), bold=True, align="right")
            book.put(ws, f"C{line}", step, down_fmt, color="808080")
            for other in "DEFGH":
                book.put(ws, f"{other}{line}", None, fmt)
        ws[f"F{top + 5}"].border = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
        ws[f"D{top + 3}"] = DataTableFormula(
            ref=f"D{top + 3}:H{top + 7}", dt2D=True, dtr=True,
            r1=f"D{book.at['Sensitivity', f'adder_{across}']}", r2=f"D{book.at['Sensitivity', f'adder_{down}']}")

    capital = ("cost_of_capital", "cost of capital", PERCENT2)
    synergies = ("synergies", "yearly synergy run-rate, CAD millions", MONEY)
    table(16, "shaw_value", "Shaw value per share, growth method (CAD)", "[DCF!$value_per_share]", PRICE,
          capital, ("growth", "growth after 2027", PERCENT2))
    table(26, "net_value", "Net value to Rogers, growth method (CAD millions)", "[Returns!$net_value]", MONEY, synergies, capital)
    book.put(ws, "B24", '="A value isn\'t meaningful with less than "&TEXT([as:check.rate_growth_gap]*100,"0")&" points between the '
             'two rates, as in the top right corner of the base case."', color="595959")
    book.put(ws, "B34", "The integration bill scales with the run-rate here. The break-even figures hold it fixed, so this grid "
             "doesn't cross 0 at them.", color="595959")
    table(36, "accretion", "Accretion (dilution) in 2024E, the first year of full synergies", "[Accretion!accretion@2024E]",
          PERCENT, synergies, ("debt_rate", "interest rate on deal debt", PERCENT2))

    book.put(ws, "B46", "Earnings per share with no synergies, by a full run of the model (used in Checks)", bold=True)
    for i, year in enumerate(YEARS[3:]):
        column = get_column_letter(4 + i)
        ws[f"{column}46"].border = Border(bottom=THIN)
        book.put(ws, f"{column}47", year, bold=True, align="right")
        book.put(ws, f"{column}48", f"=[Accretion!eps_merged@{year}]", PRICE)
        book.put(ws, f"{column}49", None, PRICE)
    for i in range(1, 4):
        ws.cell(46, i).border = Border(bottom=THIN)
    book.put(ws, "B48", "Live scenario")
    book.put(ws, "A49", "no_synergy_eps", color="808080")
    book.put(ws, "B49", "Synergies taken out by the adder")
    book.put(ws, "C49", "=-([ProForma!$run_rate]-[$adder_synergies])", MONEY)
    book.at["Sensitivity", "no_synergy_eps"] = 49
    ws["D49"] = DataTableFormula(ref="D49:I49", r1=f"D{book.at['Sensitivity', 'adder_synergies']}")

    def one_way(top, title, axis, outputs, steps):
        """One adder, down column C, against several results."""
        book.put(ws, f"B{top}", title, bold=True)
        book.put(ws, f"B{top + 2}", "Live scenario")
        for i in range(1, 9):
            ws.cell(top, i).border = Border(bottom=THIN)
        end = get_column_letter(3 + len(outputs))
        for i, (label, formula, fmt) in enumerate(outputs):
            column = get_column_letter(4 + i)
            book.put(ws, f"{column}{top + 1}", label, bold=True, wrap=True, align="right")
            book.put(ws, f"{column}{top + 2}", f"={formula}", fmt).border = Border(bottom=THIN)
            for j in range(len(steps)):
                book.put(ws, f"{column}{top + 3 + j}", None, fmt)
        ws.row_dimensions[top + 1].height = 38
        for j, (name, step) in enumerate(steps):
            line = top + 3 + j
            book.at["Sensitivity", name] = line
            book.put(ws, f"A{line}", name, color="808080")
            book.put(ws, f"B{line}", f"={level(axis)}+C{line}", PERCENT2, bold=True, align="right")
            book.put(ws, f"C{line}", step, PERCENT2, color=None if step else "808080")
        ws[f"D{top + 3}"] = DataTableFormula(ref=f"D{top + 3}:{end}{top + 2 + len(steps)}",
                                             r1=f"D{book.at['Sensitivity', f'adder_{axis}']}")

    one_way(52, "Net value and break-even synergies over CIBC's range for the cost of capital", "cost_of_capital", [
        ("Net value, growth", "[Returns!$net_value]", MONEY),
        ("Net value, multiple", "[Returns!$net_value_multiple]", MONEY),
        ("Synergies needed, growth", "[Returns!$synergies_needed]", MONEY),
        ("Synergies needed, multiple", "[Returns!$synergies_needed_multiple]", MONEY),
    ], [("range_low", f"=[fact:CIBC.wacc_low.2021-03-12]-({level('cost_of_capital')})"), ("range_base", 0),
        ("range_high", f"=[fact:CIBC.wacc_high.2021-03-12]-({level('cost_of_capital')})")])
    book.put(ws, "B58", "Synergies needed hold the live scenario's integration bill fixed; in the net value grid above it "
             "scales with the run-rate.", color="595959")
    one_way(60, "Accretion (dilution) in 2024E and payout in 2023E, at the banks' debt cost for Shaw and at Rogers' own average rate", "debt_rate", [
        ("With synergies", "[Accretion!accretion@2024E]", PERCENT),
        ("Without synergies", "[Accretion!accretion_no_synergies@2024E]", PERCENT),
        ("Dividends over free cash flow", "[ProForma!payout_free_cash_flow@2023E]", PERCENT),
    ], [("rate_base", 0), ("rate_rogers", f"=[as:rogers.debt_rate]-({level('debt_rate')})")])


def write_scenarios(book, scenarios):
    ws = book.sheet("Scenarios", "Scenarios", "Type a scenario number in the yellow cell and the whole workbook follows. The "
                    "table runs every scenario and doesn't change with it.", [18, 34, *[16] * 9, 21], "C5")
    count = len(scenarios)
    book.at["Scenarios", "selector"] = 4
    book.put(ws, "A4", "selector", color="808080")
    book.put(ws, "B4", "Live scenario, by number", bold=True)
    book.put(ws, "C4", "number", color="808080")
    book.put(ws, "D4", 1, WHOLE, True, BLUE).fill = YELLOW
    book.put(ws, "E4", f"=INDEX(Inputs!$E$4:${get_column_letter(4 + count)}$4,[$selector])", indent=1)
    valid = DataValidation(type="whole", operator="between", formula1="1", formula2=str(count), allow_blank=False,
                           showErrorMessage=True, errorTitle="Scenario", error=f"Type a whole number from 1 to {count}.")
    ws.add_data_validation(valid)
    valid.add("D4")
    book.wb.defined_names["scenario"] = DefinedName("scenario", attr_text="Scenarios!$D$4")  # the macro uses this name

    head = SCENARIO_HEADER
    book.header(ws, head - 1, ["", "", "Accretion 2022E", "Accretion 2023E", "Accretion 2024E", "Leverage at closing",
                               "Leverage 2024E", "Net value, growth method, CAD millions",
                               "Net value, multiple method, CAD millions", "Return on the deal 2024E", "Cost of capital",
                               "Largest balance error"])
    ws.row_dimensions[head - 1].height = 38
    for i, text in enumerate(["number", "name", *(name for name, _, _ in SCENARIO_OUTPUTS)]):
        book.put(ws, f"{get_column_letter(1 + i)}{head}", text, color="808080", align="left" if i < 2 else "right")
    book.put(ws, f"A{head + 1}", "live")
    book.put(ws, f"B{head + 1}", "=E4", bold=True)
    end = get_column_letter(2 + len(SCENARIO_OUTPUTS))
    for i, (_, formula, fmt) in enumerate(SCENARIO_OUTPUTS):
        book.put(ws, f"{get_column_letter(3 + i)}{head + 1}", f"={formula}", fmt, bold=True)
    for i in range(count):
        line = head + 2 + i
        book.put(ws, f"A{line}", f"={book.inputs[f'scenario:{i}:number']}", WHOLE, align="left")
        book.put(ws, f"B{line}", None)
        for j, (_, _, fmt) in enumerate(SCENARIO_OUTPUTS):
            book.put(ws, f"{get_column_letter(3 + j)}{line}", None, fmt)
    for i in range(1, 3 + len(SCENARIO_OUTPUTS)):
        ws.cell(head + 1, i).border = Border(bottom=THIN)
    book.put(ws, f"B{head + 3 + count}", "Slower growth and the bad case hit Rogers alone too. Accretion compares the merged "
             "company with that weaker Rogers,", color="595959")
    book.put(ws, f"B{head + 4 + count}", "so a high accretion there doesn't mean a good deal. Compare net value, and compare "
             "the return with the cost of capital in the same row.", color="595959")
    # A data table reads its steps from the column on its left, so the names are results too.
    ws[f"B{head + 2}"] = DataTableFormula(ref=f"B{head + 2}:{end}{head + 1 + count}", r1="D4")


def write_checks(book, checks):
    ws = book.sheet("Checks", "Checks", "Each check passes when its value is within the tolerance either way, unless it says otherwise. "
                    "Balances are in CAD millions, so 0.001 is a thousand dollars.", [24, 96, 14, 14, 10], "A5")
    book.header(ws, 4, ["id", "description", "value", "tolerance", "pass"])
    ws["C4"].alignment = Alignment(vertical="top", horizontal="right")
    line = 4
    for name, label, formula, *tolerance in checks:
        line += 1
        book.at["Checks", name] = line
        book.put(ws, f"A{line}", name, color="808080")
        book.put(ws, f"B{line}", label)
        book.put(ws, f"C{line}", formula, "#,##0.0000;(#,##0.0000);0.0000")
        book.put(ws, f"D{line}", tolerance[0] if tolerance else "=1/1000", "#,##0.000")
        passes = f"C{line}>=D{line}" if name == "rate_growth_gap" else f"ABS(C{line})<=D{line}"
        book.put(ws, f"E{line}", f"=IF(ISNUMBER(C{line}),IF({passes},1,0),0)", WHOLE)
    total = line + 1
    book.at["Checks", "all_checks"] = total
    book.put(ws, f"A{total}", "all_checks", color="808080")
    book.put(ws, f"B{total}", "Every check passes", bold=True)
    book.put(ws, f"E{total}", f"=IF(SUM(E5:E{line})=ROWS(E5:E{line}),1,0)", WHOLE, bold=True)
    for i in range(1, 6):
        ws.cell(total, i).border = Border(top=THIN)
    ws.conditional_formatting.add(f"E5:E{total}", CellIsRule(operator="equal", formula=["1"],
                                                            fill=PatternFill("solid", bgColor="C6EFCE")))
    ws.conditional_formatting.add(f"E5:E{total}", CellIsRule(operator="equal", formula=["0"],
                                                            fill=PatternFill("solid", bgColor="FFC7CE")))


def write_cover(book):
    ws = book.sheet("Cover", "Rogers buys Shaw: the deal as it looked in March 2021",
                    "A merger model that uses only what was public when the deal was announced on March 15, 2021, and in "
                    "Shaw's circular that April.", [3, 62, 22, 21, 21, 74], "A4")
    ws.print_title_rows = None
    book.put(ws, "B4", "Not investment advice. Not connected to Rogers or Shaw.", bold=True)
    book.put(ws, "B6", "All checks", bold=True)
    light = book.put(ws, "D6", '=IF([Checks!all_checks@=E]=1,"PASS","FAIL")', bold=True, align="center")
    light.border = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
    for text, colour in (("PASS", "C6EFCE"), ("FAIL", "FFC7CE")):
        ws.conditional_formatting.add("D6", FormulaRule(formula=[f'$D$6="{text}"'],
                                                       fill=PatternFill("solid", bgColor=colour)))
    book.put(ws, "B7", "Live scenario", bold=True)
    book.put(ws, "D7", "=Scenarios!$E$4", align="center")
    book.put(ws, "F7", "Change it on the Scenarios sheet", color="595959", indent=1)

    line = 8

    def block(headers, results):
        """label, unit, two columns of (formula or text, format), and a note."""
        nonlocal line
        line += 2
        book.header(ws, line, headers, start=2)
        for column in "BCF":
            ws[f"{column}{line}"].alignment = Alignment(vertical="top", horizontal="left", indent=column == "F")
        for label, unit, first, second, note in results:
            line += 1
            book.put(ws, f"B{line}", label)
            book.put(ws, f"C{line}", unit, color="808080")
            for column, pair in (("D", first), ("E", second)):
                if pair:
                    book.put(ws, f"{column}{line}", pair[0], pair[1], align="right")
            if note:
                note = note.replace("{model}", f"D{line}").replace("{announced}", f"E{line}")
                book.put(ws, f"F{line}", note, color=None if note.startswith("=") else "595959", indent=1)

    def accretion(id, year="2022E"):
        return f"=[Accretion!{id}@{year}]", PERCENT

    def announced(id, fmt):
        return f"=[fact:Deal.{id}.2021-03-15]", fmt

    def verdict(yes, no):
        return f'=IF({{model}}>0,"{yes}","{no}")'

    rises, times = ("significant rise", None), 'TEXT({announced},"0.0")&"x"'
    leverage = ('=IF(ROUND({model},0)<>{announced},"The model disagrees",'
                f'IF({{model}}<{{announced}},"The model is a little lower than "&{times},"The model agrees"))')
    payout = ('=IF({model}>={announced},"The model disagrees: still above "&TEXT({announced},"0%"),'
              'IF(ROUND({model},1+1)={announced},"The model agrees, but only just","The model agrees"))')
    block(["What Rogers announced, and what the model shows", "Unit", "Model", "Announced", "Does the model agree?"], [
        ("Earnings per share against Rogers alone, 2022E, the first year", "ratio", accretion("accretion"), rises,
         verdict("The model agrees on the direction", "The model disagrees: earnings per share fall in the first year")),
        ("The same, before uplift amortization and integration costs", "ratio", accretion("accretion_cash"), rises,
         verdict("The model agrees only if these costs are left out", "The model disagrees even without these costs")),
        ("Operating cash flow per share against Rogers alone, 2022E", "ratio", accretion("accretion_cash_flow"), rises,
         verdict("The model agrees on cash flow per share", "The model disagrees on cash flow per share too")),
        ("Leverage at closing, on 2021E figures", "multiple", ("=[ProForma!$leverage_closing]", MULTIPLE),
         announced("promise_leverage_at_close", '"just over "0.0"x"'), leverage),
        ("Leverage with the new debt, on FY2020 figures", "multiple", ("=[ProForma!$leverage_2020]", MULTIPLE),
         announced("promise_leverage_at_close", '"just over "0.0"x"'), leverage),
        ("Dividends over net income, 2023E, 24 months after closing", "ratio", ("=[ProForma!payout@2023E]", PERCENT),
         announced("promise_payout_ratio", '"below "0%'), payout),
        ("Dividends over free cash flow, 2023E", "ratio", ("=[ProForma!payout_free_cash_flow@2023E]", PERCENT),
         announced("promise_payout_ratio", '"below "0%'), payout + '&". The release doesn\'t say which ratio it means"'),
        ('="The same, with deal debt at "&TEXT([as:rogers.debt_rate],"0.00%")&", Rogers\' own rate"', "ratio",
         ("=[Sensitivity!rate_rogers@=F]", PERCENT), announced("promise_payout_ratio", '"below "0%'), payout),
        ("Enterprise value paid, at the announcement", M, ("=[Deal!$ev_paid]", MONEY),
         announced("transaction_value_approx", MONEY), "The release rounds to the nearest billion"),
        ("Synergies, yearly run-rate", "CAD millions per year", ("=[ProForma!$run_rate]", MONEY),
         announced("promise_synergies", '"more than "#,##0'), "Taken from the release: an input here, not a finding"),
    ])

    def two(id):
        return (f"=[Returns!${id}]", MONEY), (f"=[Returns!${id}_multiple]", MONEY)

    def tens(value):
        """Rounded to the nearest ten: the method isn't more precise than that."""
        return f'TEXT(ROUND(MAX(0,{value})/100,1)*100,"#,##0")'

    def spread(column):
        low, high = (f"{f}([Sensitivity!range_low@={column}],[Sensitivity!range_high@={column}])" for f in ("MIN", "MAX"))
        return f'="about "&{tens(low)}&" to "&{tens(high)}', None

    block(["Is the price earned back?", "Unit", "Growth method", "Multiple method", "Note"], [
        ("Shaw value per share, alone", "CAD per share", ("=[DCF!$value_per_share]", PRICE),
         ("=[DCF!$value_per_share_multiple]", PRICE), '="The offer is $"&TEXT([Deal!$offer_price],"0.00")'),
        ("Net value to Rogers, at closing", M, *two("net_value"), "Shaw and the synergies, less the price and fees"),
        (('="Synergies needed to break even, cost of capital "&TEXT([fact:CIBC.wacc_low.2021-03-12],"0.0%")&" to "'
         '&TEXT([fact:CIBC.wacc_high.2021-03-12],"0.0%")'), "CAD millions per year", spread("F"), spread("G"),
         "A range over CIBC's cost of capital, to the nearest ten"),
        ('="The same, at the live cost of capital of "&TEXT([DCF!$wacc],"0.0%")', "CAD millions per year",
         (f'="about "&{tens("[Returns!$synergies_needed]")}', None),
         (f'="about "&{tens("[Returns!$synergies_needed_multiple]")}', None),
         '="With the integration bill held at "&TEXT(-SUM([ProForma!integration@2022E:2027E]),"#,##0")'),
        ("Return on the deal, 2024E", "ratio", ("=[Returns!return_on_deal@2024E]", PERCENT), None,
         '="After tax and with synergies. The cost of capital is "&TEXT([DCF!$wacc],"0.0%")'),
    ])

    block(["Earnings per share against Rogers alone", "Unit", "With synergies", "Without synergies", "Note"], [
        *((year, "ratio", accretion("accretion", year), accretion("accretion_no_synergies", year), None)
          for year in ("2022E", "2023E")),
        ('="2024E, deal debt at "&TEXT([ProForma!$deal_debt_rate],"0.00%")', "ratio", accretion("accretion", "2024E"),
         accretion("accretion_no_synergies", "2024E"),
         '="The base rate, "&TEXT([as:deal.debt_rate],"0.0%")&", is the higher of the two banks\' debt costs for Shaw, not a Rogers quote"'),
        ('="2024E, deal debt at "&TEXT([as:rogers.debt_rate],"0.00%")', "ratio",
         ("=[Sensitivity!rate_rogers@=D]", PERCENT), ("=[Sensitivity!rate_rogers@=E]", PERCENT),
         "Rogers' own average rate in 2020"),
    ])

    block(["Paying for it", "Unit", "Model", "", "Note"], [
        ("New debt", M, ("=[Deal!$new_debt]", MONEY), None, None),
        ("Goodwill", M, ("=[Deal!$goodwill]", MONEY), None, "Depends on our judgement of customer relationships"),
        ("Value of the synergies, at closing", M, ("=[Returns!$value_synergies]", MONEY), None,
         "After tax and integration costs"),
        ("Investment promised in the release, if all of it were new", M, ("=[Returns!$extra_investment_cost]", MONEY), None,
         "Not in net value. The release doesn't say how much of it is new spending"),
    ])

    line += 2
    book.put(ws, f"B{line}", "Simplifications that matter", bold=True)
    for text in (
        ("Closing is assumed at the start of 2022 (the release says the first half), and values are at that date. Shaw's year "
        "to August stands in for the calendar year."),
        "Rogers alone puts all its spare cash into repaying debt.",
        ('="From 2022E to 2027E Shaw spends less than its depreciation, as its guidance for 2021 implies. Spending the same as '
         'depreciation would take "&TEXT(-SUMPRODUCT([Shaw!depreciation@2022E:2027E]-[Shaw!capex@2022E:2027E]'
         '-[Shaw!lease_principal@2022E:2027E],[DCF!discount_factor@2022E:2027E]),"#,##0")&" off net value."'),
        ('="Dividends over free cash flow leave out integration costs. After those, the 2023E figure is "'
         '&TEXT(-[ProForma!dividends@2023E]/([ProForma!free_cash_flow@2023E]+[ProForma!integration@2023E]),"0.0%")&"."'),
        ('="Shaw\'s debt comes over at book value. At its fair value in August 2020, goodwill would be "'
        '&TEXT([Deal!$goodwill_debt_at_fair_value],"#,##0")&" instead of "&TEXT([Deal!$goodwill],"#,##0")'
         '&", and net value up to "&TEXT([Deal!$goodwill_debt_at_fair_value]-[Deal!$goodwill],"#,##0")&" lower."'),
        ("Shaw's restricted, performance and deferred share units are left out: $36 million at August 2020 (Shaw 2020 Annual "
        "Report, PDF page 116)."),
        ("Four of the five precedent multiples are from before IFRS 16 (2019), which raised EBITDA by moving rent out of it, "
         "so they aren't fully comparable with Shaw's."),
        ('="The "&TEXT([fact:Deal.promise_5g_investment.2021-03-15]+[fact:Deal.promise_rural_fund.2021-03-15]'
         '+[fact:Deal.promise_extra_investment.2021-03-15],"#,##0")&" the release promises to invest isn\'t in net value. '
         'If all of it were new, spread over five years, it would cost "&TEXT([Returns!$extra_investment_cost],"#,##0")&" in money at closing, before any tax saving."'),
        ("The release promises not to raise wireless prices for Freedom Mobile customers for at least three years. That price "
         "freeze isn't modelled."),
        ('="The Shaw family gets "&TEXT([Deal!$new_shares]/([Rogers!shares@2021E]+[Deal!$new_shares]),"0.0%")'
        '&" of the merged company, so that part of the net value is theirs."'),
    ):
        line += 1
        book.put(ws, f"B{line}", text)

    line += 2
    book.put(ws, f"B{line}", "Colours and signs", bold=True)
    for text, colour in (("Blue: a typed input, with its document and page or its reason", BLUE), ("Black: a formula", BLACK),
                         ("Green: a formula that reads another sheet", GREEN)):
        line += 1
        book.put(ws, f"B{line}", text, color=colour)
    line += 1
    book.put(ws, f"B{line}", "Yellow fill: a judgement of ours, or a cell meant to be changed").fill = YELLOW
    line += 1
    book.put(ws, f"B{line}", "A years: actual. E years: our forecast. Money is in millions of Canadian dollars unless a cell "
             "says otherwise. Costs, taxes, spending and dividends are negative.")


def announcement_book():
    """The 13 announcement-day sheets, with formulas still waiting for Book.finish."""
    facts, assumptions = read("facts_announcement.csv"), read("assumptions.csv")
    scenarios, sources = read("scenarios.csv"), read("sources.csv")
    notes = {f["line"].removesuffix("_ev"): f["note"].split(";")[0] for f in facts
             if f["entity"] == "Precedent" and f["line"].endswith("_ev")}
    book = Book()
    write_cover(book)
    write_inputs(book, facts, assumptions, scenarios, sources)
    yearly, single = [30, 52, 18, *[11.5] * 9], [24, 62, 22, 16, 50]
    for name, title, subtitle, specs in (
        ("Rogers", "Rogers alone", "Calendar years. CAD millions unless a row says otherwise.", ROGERS),
        ("Shaw", "Shaw alone", "Fiscal years to August. CAD millions unless a row says otherwise.", SHAW),
        ("DCF", "What Shaw is worth alone", "Free cash flow discounted to closing, the start of 2022.", DCF),
        ("Comps", "What similar deals paid", "Five precedents, applied to Shaw's FY2020 EBITDA.", comps_rows(notes)),
        ("Deal", "The price, how it is paid, and goodwill", "Closing is assumed at the start of 2022.", DEAL),
        ("ProForma", "The merged company", "Closing balance sheet, then 2022E to 2027E.", PROFORMA),
        ("Accretion", "Earnings per share: merged against Rogers alone",
         "Accretion is the merged figure over Rogers alone, less 1.", ACCRETION),
        ("Returns", "Value and return for Rogers", "Values are at closing, the start of 2022.", RETURNS),
    ):
        has_years = name not in ("Comps", "Deal")
        ws = book.sheet(name, title, subtitle, yearly if has_years else single, "D5" if has_years else "A5")
        book.rows(ws, specs, YEARS if has_years else ["Value", ""])
    write_sensitivity(book, scenarios)
    write_scenarios(book, scenarios)
    write_checks(book, check_rows(len(scenarios), sorted({a["id"] for a in assumptions if a["period"].endswith("E")})))
    return book


def build():
    book = announcement_book()
    book.finish()
    return book.wb


if __name__ == "__main__":
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    build().save(OUTPUT)
    print(f"Wrote {OUTPUT}. Now run scripts/excel.py on it: the values are still empty.")
