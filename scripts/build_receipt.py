"""Write the final workbook: the 13 announcement-day sheets unchanged, plus Receipt, Forecast, Peers and Results.

    uv run python scripts/build_receipt.py
    uv run python scripts/excel.py model/final/deal_receipt.xlsx               # Excel fills in the values
    uv run python scripts/add_macro.py model/final/deal_receipt.xlsx model/final/deal_receipt.xlsm

Formulas name rows as in build_model.py. Besides those, [later:Rogers.revenue.FY2024.RCI_AR24] is a figure on
Results, and title:, page: and period: with the same id are its document, page and period.
"""
import re

from build_model import (
    BLACK,
    BLUE,
    MONEY,
    MULTIPLE,
    PERCENT,
    PERCENT2,
    PRICE,
    ROOT,
    THIN,
    M,
    announcement_book,
    fact_format,
    number,
    read,
    words,
)
from openpyxl.formatting.rule import FormulaRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat

OUTPUT = ROOT / "model" / "final" / "deal_receipt.xlsx"
NEW_SHEETS = ["Receipt", "Forecast", "Peers", "Results"]
FORMULA_SHEETS = NEW_SHEETS[:3]
GREY_TEXT = "595959"
RCI = {2022: "RCI_AR23", 2023: "RCI_AR23", 2024: "RCI_AR24", 2025: "RCI_AR25"}  # the report chosen for each year
CLOSING = "2023-04-03.RCI_AR23"
DASHES = Side(style="dashed", color="808080")
GOOD, BAD, UNSURE = "C6EFCE", "FFC7CE", "FFEB9C"
RATE = "[as:general.tax_rate]"
EBITDA = "adjusted_ebitda"


def rogers(line, year):
    return f"[later:Rogers.{line}.FY{year}.{RCI[year]}]"


def shaw(line):
    return f"[later:Shaw.{line}.FY2022.SHAW_AR22]"


def bought(line):
    return f"[later:Shaw.{line}.{CLOSING}]"


def cite(id):
    return f'[title:{id}]&", PDF page "&[page:{id}]'


def line(book, ws, at, id, label, unit, cells, fmt=MONEY, total=False, note=None, note_column="H"):
    """One row: cells maps a column to a formula, or to a formula and its own format."""
    if id:
        assert (ws.title, id) not in book.at, f"{ws.title}: {id} twice"
        book.at[ws.title, id] = at
        book.put(ws, f"A{at}", id, color="808080")
    book.put(ws, f"B{at}", label, bold=total, color=BLACK, wrap=True)  # words stay black or grey: colours are for figures
    book.put(ws, f"C{at}", unit, color="808080", wrap=True)
    for column, value in cells.items():
        value, own = value if isinstance(value, tuple) else (value, fmt)
        text = own is None
        cell = book.put(ws, f"{column}{at}", value, own, total, align="right", wrap=text)
        if total:
            cell.border = Border(top=THIN)
    if note:
        book.put(ws, f"{note_column}{at}", note, color=GREY_TEXT, wrap=True, indent=1)


# ---------------------------------------------------------------- Peers

def peer_figure(peer, line_name, year, report):
    """TELUS prints no operating costs for its telecom segment, so they are revenue less adjusted EBITDA."""
    def printed(name):
        return f"[later:{peer}.{name}.FY{year}.{'BCE' if peer == 'BCE' else 'T'}_AR{report}]"

    if line_name == "costs":
        return f"=-{printed('operating_costs')}" if peer == "BCE" else f"={printed('revenue')}-{printed(EBITDA)}"
    return f"={printed(line_name)}"


def write_peers(book):
    ws = book.sheet("Peers", "What happened at BCE and TELUS, which didn't merge",
                    "Each step compares two years printed in the same report. The average is the mean of the two results.",
                    [30, 56, 18, 13, 13, 13, 3, 60], "A5")
    book.header(ws, 4, ["Row id", "", "Unit", "BCE", "TELUS", "Average"])
    at = 4
    for title, name in (("Telecom revenue", "revenue"), ("Telecom operating costs", "costs"),
                        ("Telecom adjusted EBITDA", EBITDA)):
        at += 1
        section(book, ws, at, title, "F")
        for year, report in ((2022, 23), (2023, 23), (2023, 24), (2024, 24)):
            at += 1
            line(book, ws, at, f"{name}_{year}_in_{report}_report", f"{year}, from the 20{report} report", M,
                 {c: peer_figure(p, name, year, report) for c, p in (("D", "BCE"), ("E", "TELUS"))},
                 note={"revenue": "BCE: Bell Communication and Technology Services. TELUS: TELUS technology solutions",
                       "costs": "TELUS: revenue less adjusted EBITDA"}.get(name) if (year, report) == (2022, 23) else None)
    at += 1
    section(book, ws, at, "Year by year", "F")
    for name, label in (("costs", "Cost growth"), (EBITDA, "Adjusted EBITDA growth")):
        for year, report in ((2023, 23), (2024, 24)):
            at += 1
            line(book, ws, at, f"{name}_growth_{year}", f"{label}, {year}", "ratio",
                 {c: f"=[{name}_{year}_in_{report}_report]/[{name}_{year - 1}_in_{report}_report]-1" for c in "DE"}, PERCENT)
    for year, report in ((2023, 23), (2024, 24)):
        at += 1
        line(book, ws, at, f"margin_change_{year}", f"Change in adjusted EBITDA margin, {year}", "ratio",
             {c: f"=[{EBITDA}_{year}_in_{report}_report]/[revenue_{year}_in_{report}_report]"
                 f"-[{EBITDA}_{year - 1}_in_{report}_report]/[revenue_{year - 1}_in_{report}_report]" for c in "DE"}, PERCENT2)
    at += 1
    section(book, ws, at, "2022 to 2024, the two steps together (used on Receipt)", "F")
    for id, label, formula, fmt in (
        ("cost_growth", "Cost growth", "=(1+[costs_growth_2023])*(1+[costs_growth_2024])-1", PERCENT2),
        ("ebitda_growth", "Adjusted EBITDA growth", f"=(1+[{EBITDA}_growth_2023])*(1+[{EBITDA}_growth_2024])-1", PERCENT2),
        ("margin_change", "Change in adjusted EBITDA margin", "=[margin_change_2023]+[margin_change_2024]", PERCENT2),
    ):
        at += 1
        line(book, ws, at, id, label, "ratio", {"D": formula, "E": formula, "F": f"=AVERAGE([{id}@=D],[{id}@=E])"}, fmt, True)
    at += 1
    for text in ("Two companies are a weak control. No test of chance is possible, and the two disagree about costs.",
                 "TELUS bought LifeWorks in September 2022. A full year of it from 2023 lifts TELUS' cost growth.",
                 ("Quebecor is left out because it bought Freedom Mobile, most of Shaw's wireless business. Cogeco is left out because its "
                 "site blocks automated access, and Rogers part-owned it.")):
        at += 1
        book.put(ws, f"B{at}", text, color=GREY_TEXT)


def section(book, ws, at, title, last):
    book.put(ws, f"B{at}", title, bold=True)
    for column in range(1, ord(last) - ord("A") + 2):
        ws.cell(at, column).border = Border(bottom=THIN)


# ---------------------------------------------------------------- Forecast

def ratio_of_capital(ebitda, depreciation, equity, borrowings, leases, cash):
    return f"=({ebitda}-({depreciation}))*(1-{RATE})/({equity}+{borrowings}+{leases}-({cash}))"


def actual_return_on_capital(year):
    def r(name):
        return rogers(name, year)

    return ratio_of_capital(
        r(EBITDA), f"-{r('depreciation_amortization')}", r("total_equity"),
        f"{r('short_term_borrowings')}+{r('long_term_debt_current')}+{r('long_term_debt')}",
        f"{r('lease_liabilities_current')}+{r('lease_liabilities')}",
        r("cash") + (f"+{r('restricted_cash')}" if year == 2022 else ""))


def forecast_rows():
    """id, label, unit, forecast, forecast without wireless, actual, format, note."""
    def f(name):
        return f"[ProForma!{name}@2024E]"

    wireless = "[Shaw!revenue_wireless@2024E]"
    y = 2024
    return [
        ("revenue", "Revenue", M, f"={f('revenue')}", f"=[revenue@=D]-{wireless}", f"={rogers('revenue', y)}", MONEY, None),
        ("operating_costs", "Operating costs", M, "=[revenue]-[ebitda]", "=[revenue]-[ebitda]",
         f"=-{rogers('operating_costs', y)}", MONEY, '="The forecast is after "&TEXT([ProForma!synergies@2024E],"#,##0")&" of synergies"'),
        ("ebitda", "Adjusted EBITDA", M, f"={f('ebitda')}", "=[ebitda@=D]-[Shaw!ebitda_wireless@2024E]",
         f"={rogers(EBITDA, y)}", MONEY, None),
        ("margin", "Adjusted EBITDA margin", "ratio", *["=[ebitda]/[revenue]"] * 3, PERCENT, None),
        ("capex", "Capital spending", M, f"=-{f('capex')}", f"=[capex@=D]-[Shaw!$capex_share]*{wireless}",
         f"=-{rogers('capital_expenditures', y)}", MONEY, None),
        ("depreciation", "Depreciation and amortization", M, f"=-({f('depreciation')}+{f('uplift_amortization')})",
         f"=[depreciation@=D]-[Shaw!$depreciation_share]*{wireless}", f"=-{rogers('depreciation_amortization', y)}", MONEY,
         "Forecast includes the amortization of Shaw's customer relationships"),
        ("finance_costs", "Finance costs", M, f"=-{f('interest')}", None, f"=-{rogers('finance_costs', y)}", MONEY, None),
        ("net_income", "Net income", M, f"={f('net_income')}", None, f"={rogers('net_income', y)}", MONEY,
         f'="Actual is after "&TEXT(-{rogers("restructuring", y)},"#,##0")&" of restructuring and other costs; the forecast has none"'),
        ("eps", "Earnings per share, as reported", "CAD per share", f"={f('eps')}", None, f"={rogers('eps_basic', y)}", PRICE, None),
        ("eps_adjusted", "Earnings per share, adjusted", "CAD per share", "=[Accretion!eps_cash_merged@2024E]", None,
         f"={rogers('adjusted_eps_basic', y)}", PRICE,
         "Both leave out restructuring and the uplift in customer relationships. Rogers also leaves out the uplift in Shaw's property"),
        ("leverage", "Net debt over adjusted EBITDA, Rogers' definition", "multiple", f"={f('leverage')}", None,
         f"={rogers('debt_leverage_ratio', y)}", MULTIPLE, None),
        ("payout_net_income", "Dividends over net income", "ratio", f"={f('payout')}", None,
         f"={rogers('payout_net_income', y)}", PERCENT, None),
        ("payout_free_cash_flow", "Dividends over free cash flow", "ratio", f"={f('payout_free_cash_flow')}", None,
         f"={rogers('payout_free_cash_flow', y)}", PERCENT, None),
        ("return_on_capital", "Return on invested capital, after tax", "ratio",
         ratio_of_capital(f("ebitda"), f"-{f('depreciation')}-{f('uplift_amortization')}", f("equity"), f("debt"),
                          f("leases"), f("cash")), None, actual_return_on_capital(y), PERCENT, "Same tax rate for both"),
        ("goodwill", "Goodwill from the deal, at closing", M, "=[Deal!$goodwill]", None, f"={bought('goodwill')}", MONEY,
         "Actual from the purchase note, April 3, 2023"),
    ]


def write_forecast(book):
    ws = book.sheet("Forecast", "A forecast from 2021 documents against what happened in 2024",
                    "Calendar 2024, the first full year together. The forecast is the announcement-day model, not re-run: only "
                    "Shaw's wireless business is taken out. "
                    "We built it in December 2026, before opening the later reports, but not blind: we knew that the deal had closed and that Rogers had reported $1 billion of savings, a few later debt figures, and some 2022 and 2023 results for BCE and TELUS.", [26, 48, 16, 13, 16, 13, 13, 15, 72], "A5")
    book.header(ws, 3, ["", "", "", "Forecast", "Forecast without wireless", "Actual", "Actual less forecast", "Difference, share"])
    book.header(ws, 4, ["Row id", "", "Unit", "forecast", "without_wireless", "actual", "difference", "difference_share"])
    ws.row_dimensions[3].height = 26
    ws.print_title_rows = None
    at = 4
    for id, label, unit, forecast, without, actual, fmt, note in forecast_rows():
        at += 1
        base = "E" if without else "D"
        cells = {"D": forecast, "E": without, "F": actual, "G": f"=[{id}@=F]-[{id}@={base}]",
                 "H": (f"=[{id}@=G]/[{id}@={base}]", PERCENT)}
        line(book, ws, at, id, label, unit, {c: v for c, v in cells.items() if v}, fmt, note=note, note_column="I")
    for text in (("Compared with the forecast without wireless where there is one: most of it, Freedom Mobile, was sold to Quebecor, and Shaw Mobile stayed with Rogers. Finance costs, net income, earnings per share, leverage, "
                 "payout and return on capital still include all of Shaw's wireless business."),
                 ("The forecast assumed a closing at the start of 2022, so its 2024 is the third year together and has had more time to save "
                 "costs. The real 2024 was months 10 to 21.")):
        at += 1
        book.put(ws, f"B{at}", text, color=GREY_TEXT, wrap=True)
        ws.merge_cells(f"B{at}:I{at}")
        ws.row_dimensions[at].height = 13

    at += 2
    book.header(ws, at, ["Rogers alone in 2024: our forecast from 2021 documents", "", "Unit", "Rogers alone", "", "Actual", "Difference",
                         "Difference, share"])
    ws[f"A{at}"].alignment = Alignment(wrap_text=False)
    ws.row_dimensions[at].height = 26
    for id, label, forecast, actual in (
        ("alone_eps", "Earnings per share, as reported", "=[Accretion!eps_alone@2024E]", "=[eps@=F]"),
        ("alone_eps_adjusted", "Earnings per share, adjusted", "=[Accretion!eps_alone@2024E]", "=[eps_adjusted@=F]"),
        ("alone_cash_flow_per_share", "Operating cash flow per share", "=[Accretion!cash_flow_alone@2024E]",
         "=[actual_cash_flow_per_share@=F]"),
    ):
        at += 1
        line(book, ws, at, id, label, "CAD per share", {"D": forecast, "F": actual, "G": f"=[{id}@=F]-[{id}@=D]",
                                                       "H": (f"=[{id}@=G]/[{id}@=D]", PERCENT)}, PRICE)

    at += 2
    book.header(ws, at, ["What Rogers reported, by year", "", "Unit", "FY2022", "FY2023", "FY2024", "FY2025"])
    ws[f"A{at}"].alignment = Alignment(wrap_text=False)
    at += 1
    for column, text in zip("DEFG", ("Rogers alone", "Shaw from April 3", "First full year", "With MLSE (sports) from July"), strict=True):
        book.put(ws, f"{column}{at}", text, color=GREY_TEXT, wrap=True, align="right")
    ws.row_dimensions[at].height = 38
    years = dict(zip("DEFG", RCI, strict=True))
    for id, label, unit, formula, fmt in (
        ("actual_revenue", "Revenue", M, lambda y: f"={rogers('revenue', y)}", MONEY),
        ("actual_ebitda", "Adjusted EBITDA", M, lambda y: f"={rogers(EBITDA, y)}", MONEY),
        ("actual_margin", "Adjusted EBITDA margin", "ratio", lambda y: "=[actual_ebitda]/[actual_revenue]", PERCENT),
        ("actual_eps", "Earnings per share, as reported", "CAD per share", lambda y: f"={rogers('eps_basic', y)}", PRICE),
        ("actual_eps_adjusted", "Earnings per share, adjusted", "CAD per share",
         lambda y: f"={rogers('adjusted_eps_basic', y)}", PRICE),
        ("actual_cash_flow_per_share", "Operating cash flow per share", "CAD per share",
         lambda y: f"={rogers('operating_cash_flow', y)}/{rogers('weighted_shares_basic', y)}", PRICE),
        ("actual_leverage", "Net debt over adjusted EBITDA, as printed", "multiple",
         lambda y: f"={rogers('debt_leverage_ratio', y)}", MULTIPLE),
        ("actual_return_on_capital", "Return on invested capital, after tax", "ratio", actual_return_on_capital, PERCENT),
        ("actual_borrowing_rate", "Rogers' average borrowing rate", "ratio",
         lambda y: f"={rogers('average_borrowing_rate', y)}", PERCENT2),
    ):
        at += 1
        line(book, ws, at, id, label, unit, {c: formula(y) for c, y in years.items()}, fmt)
    at += 1
    book.put(ws, f"B{at}", f'="Reported earnings for 2025 include "&TEXT({rogers("other_income_expense", 2025)},"#,##0")&" of other '
             'income, so they say little about the deal. Cash held for the Shaw closing at the end of 2022 counts as cash."', color=GREY_TEXT)
    at += 1
    old_ratio = "[later:Rogers.debt_leverage_ratio.FY2022.RCI_AR22]"
    book.put(ws, f"B{at}", f'="Rogers changed how it counts net debt in 2023. That moved the 2022 ratio from "&TEXT({old_ratio},"0.0")&"x to "'
                           '&TEXT([actual_leverage@=D],"0.0")&"x."', color=GREY_TEXT)


# ---------------------------------------------------------------- Receipt

PROMISE = "[fact:Deal.{}.2021-03-15]"
Q2 = "2023-06-30.RCI_Q223"
SYNERGIES = "[later:Rogers.synergies_reported.2024-03-31.RCI_Q124]"
LEVERAGE = f"[later:Rogers.pro_forma_leverage_ratio.{Q2}]"
UPLIFT = rogers("shaw_fair_value_depreciation", 2024)  # on the extra value Rogers gave Shaw's assets; negative
# Interest in 2022 on money borrowed early for Shaw, less what it earned while it waited, after tax, per share
EARLY_INTEREST = (f"-({rogers('shaw_financing_interest', 2022).replace('AR23', 'AR22')}"
                  f"+{rogers('restricted_cash_interest', 2022).replace('AR23', 'AR22')})*(1-{RATE})/{rogers('weighted_shares_basic', 2022)}")
CLOSED = f"Deal.closing_date.{CLOSING}"
DIVIDENDS = rogers("dividends_paid", 2024)  # in cash; negative
PAYOUTS = rogers("payout_free_cash_flow", 2024), rogers("payout_net_income", 2024)
COSTS = "[later:Rogers.shaw_costs.FY2021.RCI_AR22]", *(rogers("shaw_costs", y) for y in (2022, 2023, 2024))  # negative
FREEDOM_PRICE = "[later:Rogers.freedom_price.2023-04-03.RCI_AR23]"
KEPT = "[later:Rogers.shaw_mobile_customers_kept.2023-04-03.RCI_AR23]"
CONSENT = rogers("consent_fees", 2023)  # negative
OUTAGE = rogers("outage_credits", 2022)
GREW_2025 = "(AVERAGE({}/{},{}/{})-1)".format(*(f"[later:{p}.{EBITDA}.FY{y}.{d}]" for p, y, d in (
    ("BCE", 2025, "BCE_AR25"), ("BCE", 2024, "BCE_AR24"), ("TELUS", 2025, "T_AR25"), ("TELUS", 2024, "T_AR25"))))
MET, NOT_MET, CLAIMED = "met", "not met", "company says met, filings can't confirm"
# True where rounding to a whole number would move a result onto 0 or onto the promise
EDGE = "OR(AND({0}<>0,ROUND({0},0)=0),AND({0}<[synergies@=D],ROUND({0},0)>=[synergies@=D]))"
MET_OWN = "met, on Rogers' own measure only"
MET_BOTH = MET_OWN.removesuffix(" only")
WOULD, WOULD_NOT = "would be met (added later)", "would not be met (added later)"
VISIBLE, PARTLY, HIDDEN = "visible in the accounts", "partly visible", "not visible"


RISE, DOLLARS = "+0.0%;-0.0%;0.0%", '"$"0.00'


def either(test, yes=MET, no=NOT_MET):
    return f'=IF({test},"{yes}","{no}")', None


def promise_rows():
    """id, label, unit, promised, got, the figure for 2024, our 2021 forecast for Rogers alone, verdict, source."""
    promised = {i: PROMISE.format(f"promise_{i}") for i in ("synergies", "leverage_at_close", "payout_ratio")}
    latest = PROMISE.format("expected_close_latest")
    agencies = rogers("investment_grade_agencies", 2024)

    def rise(id, label, name, alone, yes=MET):
        """The label prints 2022. 2024 has to beat both that and our forecast for Rogers alone."""
        before, after = f"[Forecast!{name}@=D]", f"[Forecast!{name}@=F]"
        return (id, f'="{label} ($"&TEXT({before},"0.00")&" in 2022)"', "change, 2022 to 2024", ("significant rise", None),
                (f"=[{id}@=F]/{before}-1", RISE), (f"={after}", DOLLARS), (f"={alone}", DOLLARS), beats(id, yes))

    def beats(id, yes, no=NOT_MET):
        test = f"AND([{id}@=E]>0,[{id}@=F]>[{id}@=G])"
        if yes == MET_OWN:  # "only" while the row below, with the depreciation put back, fails
            return f'=IF({test},IF([eps_adjusted_with_depreciation@=H]="{WOULD}","{MET_BOTH}","{MET_OWN}"),"{no}")', None
        return either(test, yes, no)

    def rogers_cite(name):
        return "=" + cite(f"Rogers.{name}.FY2024.RCI_AR24")

    return [
        ("synergies", "Savings of more than $1 billion a year, within two years of closing", "CAD millions per year",
         (f"={promised['synergies']}", '"more than "#,##0'), (f"={SYNERGIES}", '"Rogers reported "#,##0'),
         None, None, either("[synergies@=E]>=[synergies@=D]", CLAIMED),
         "=" + cite(SYNERGIES[7:-1]) + '&IF([synergies@=E]=[synergies@=D],". The promise was more than $"&[synergies@=D]/1000&" billion; '
                                     'Rogers reported exactly that","")'),
        (*rise("eps_reported", "Much higher earnings per share from the first year, as reported", "actual_eps",
               "[Accretion!eps_alone@2024E]"),
         rogers_cite("eps_basic")),
        (*rise("eps_adjusted", "The same, as Rogers adjusts it", "actual_eps_adjusted", "[Accretion!eps_alone@2024E]", MET_OWN),
         rogers_cite("adjusted_eps_basic") + '&". Rogers leaves out restructuring, other one-off items and the extra '
             'depreciation that comes from the price of Shaw. The forecast for Rogers alone has none of these"'),
        ("eps_adjusted_with_depreciation", "The same, with that extra depreciation put back", "change, 2022 to 2024",
         ("significant rise", None), ("=[eps_adjusted_with_depreciation@=F]/[Forecast!actual_eps_adjusted@=D]-1", RISE),
         (f"={rogers('adjusted_eps_basic', 2024)}+{UPLIFT}*(1-{RATE})/{rogers('weighted_shares_basic', 2024)}", DOLLARS),
         ("=[Accretion!eps_alone@2024E]", DOLLARS), beats("eps_adjusted_with_depreciation", WOULD, WOULD_NOT),
         rogers_cite("shaw_fair_value_depreciation") + f'&": $"&TEXT(-{UPLIFT},"#,##0")&" million of depreciation and amortization, '
                                                       f'after tax at "&TEXT({RATE},"0.0%")&IF({EARLY_INTEREST}>0,". Money borrowed early for Shaw cost about $"'
         f'&TEXT({EARLY_INTEREST},"0.00")&" a share in 2022, after tax and after the interest it earned","")'),
        (*rise("cash_flow_per_share", "Much higher operating cash flow per share from the first year",
               "actual_cash_flow_per_share", "[Accretion!cash_flow_alone@2024E]"), rogers_cite("operating_cash_flow")),
        ("leverage", "Debt just over 5 times yearly adjusted EBITDA (profit before interest, tax, depreciation and one-off costs) at closing", "multiple, June 2023",
         (f"={promised['leverage_at_close']}", '"just over "0.0"x"'), (f"={LEVERAGE}", MULTIPLE), None, None,
         either("ROUND([leverage@=E],0)<=[leverage@=D]"),
         "=" + cite(LEVERAGE[7:-1]) + f'&". Met below 5.5x. This counts 12 months of Shaw; with only the 3 since closing it was "'
         f'&TEXT([later:Rogers.debt_leverage_ratio.{Q2}],"0.0")&"x"'),
        ("payout", "Dividends below 30% within 24 months: of free cash flow, and of net income", "ratio, 2024",
         (f"={promised['payout_ratio']}", '"below "0%'),
         (f'=TEXT({PAYOUTS[0]},"0.0##%")&" and "&TEXT({PAYOUTS[1]},"0.0##%")', None), None, None,
         either(f"MAX({PAYOUTS[0]},{PAYOUTS[1]})<[payout@=D]"),
         rogers_cite("payout_free_cash_flow") + '&". The release doesn\'t say which it means, so met needs both below "&TEXT([payout@=D],"0%")'
         f'&". The printed ratios count dividends paid in shares. Cash dividends alone were "&TEXT(-{DIVIDENDS}'
         f'/{rogers("free_cash_flow", 2024)},"0%")&" of free cash flow"'),
        ("rating", "An investment-grade credit rating kept", "agencies, end of 2024",
         ("investment grade", None), (f"={agencies}", '"investment grade at "0'), None, None,
         either(f"AND([rating@=E]>0,[rating@=E]>={rogers('investment_grade_agencies', 2023)})"),
         rogers_cite("investment_grade_agencies") + '&": S&P, Moody\'s, Fitch and DBRS Morningstar"'),
        ("closing", "Closing in the first half of 2022", "date",
         (f'="by June "&INT({latest})', None), (f'=TEXT(DATEVALUE([period:{CLOSED}]),"mmmm d, yyyy")', None), None, None,
         either(f"[later:{CLOSED}]<={latest}"), "=" + cite(CLOSED)),
    ]


def colour_words(ws, cells, colours):
    """Fill each cell by the word or number in it."""
    for word, colour in colours.items():
        shown = f'"{word}"' if isinstance(word, str) else word
        ws.conditional_formatting.add(cells, FormulaRule(
            formula=[f"{cells.split(':')[0]}={shown}"], fill=PatternFill("solid", bgColor=colour)))


def saving_word(cost, margin):
    target = PROMISE.format("promise_synergies")
    return (f'=IF(MIN({cost},{margin})>={target},"{VISIBLE}",IF(MIN({cost},{margin})>0,"{PARTLY}","{HIDDEN}"))')


def against(row, column="F"):
    """Where a return stands against the cost of capital, in words."""
    low, high = "[cost_of_capital_low@=D]", "[cost_of_capital_high@=D]"
    return f'IF([{row}@={column}]<{low},"below",IF([{row}@={column}]>{high},"above","inside the range"))'


def percent(row, column="F"):
    """A return to one decimal, or two where one would put it at an end of the cost of capital when it's outside."""
    r, low, high = f"[{row}@={column}]", "[cost_of_capital_low@=D]", "[cost_of_capital_high@=D]"
    shown = f"ROUND({r}*1000,0)/1000"
    return (f'IF(AND({r}<{low},{shown}>={low}),TEXT(INT({r}*100*100)/100/100,"0.00%"),'
            f'IF(AND({r}>{high},{shown}<={high}),TEXT(-INT(-{r}*100*100)/100/100,"0.00%"),TEXT({r},"0.0%")))')


def millions(value, sign=""):
    """A whole number, or with cents where that would put it at 0 or at the promise when it isn't there."""
    return (f'TEXT({value},IF({EDGE.format(value)},"{sign}#,##0.00;-{sign}#,##0.00","{sign}#,##0;-{sign}#,##0"))')


def more_decimals(ws, cells, test, fmt):
    """Show more decimals where the rounded figure would contradict the verdict beside it."""
    ws.conditional_formatting.add(cells, Rule(type="expression", formula=[test], dxf=DifferentialStyle(
        numFmt=NumberFormat(numFmtId=200 + len(ws.conditional_formatting), formatCode=fmt))))


def write_receipt(book):
    ws = book.sheet("Receipt", None, None, [22, 53, 17, 15, 21, 15, 15, 19, 47], "A5")
    ws.print_title_rows = None
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.column_dimensions["A"].outlineLevel, ws.column_dimensions["A"].hidden = 1, True  # row ids: press + above to see them
    ws["A1"].value = ws["A2"].value = None
    book.put(ws, "B1", "Receipt: Rogers buys Shaw").font = Font(name="Arial", size=16, bold=True)
    at = 4

    def height(lines):
        ws.row_dimensions[at].height = 12.5 * lines

    def bar(headers):
        nonlocal at
        at += 2
        book.header(ws, at, headers + [""] * (9 - len(headers)), start=1)
        ws[f"I{at}"].alignment = Alignment(vertical="top", horizontal="left", indent=1)
        for column in "ABCDEFGHI":
            ws[f"{column}{at}"].border = Border(top=DASHES, bottom=THIN)

    def add(id, label, unit, cells, fmt=MONEY, total=False, note=None, lines=1):
        nonlocal at
        at += 1
        line(book, ws, at, id, label, unit, cells, fmt, total, note, "I")
        height(lines)

    def words_only(text, lines=1):
        nonlocal at
        at += 1
        book.put(ws, f"B{at}", text, color=GREY_TEXT, wrap=True)
        ws.merge_cells(f"B{at}:I{at}")
        height(lines)

    # ---- what was promised
    at = 2
    bar(["Row id", "What was promised", "", "promised", "got", "figure_2024", "rogers_alone", "verdict", "source"])
    ws.row_dimensions[4].hidden = True  # the ids of the columns; row 3 says the same in plain words
    book.header(ws, 3, ["", "What was promised", "", "Promised", "Got", "2024 figure", "Our forecast without Shaw", "Verdict", "Source"])
    ws["H3"].alignment = Alignment(horizontal="center", vertical="top")
    ws["I3"].alignment = Alignment(horizontal="left", vertical="top", indent=1)
    ws.row_dimensions[3].height = 25
    for column in "ABCDEFGHI":
        ws[f"{column}3"].border = Border(top=DASHES, bottom=THIN)
    verdicts = at + 1
    for id, label, unit, promised, got, figure, alone, verdict, source in promise_rows():
        cells = {"D": promised, "E": got, "F": figure, "G": alone, "H": verdict}
        add(id, label, unit, {c: v for c, v in cells.items() if v}, note=source, lines={"synergies": 3, "leverage": 3, "eps_adjusted": 4, "eps_adjusted_with_depreciation": 4, "payout": 4}.get(id, 2))
        ws[f"H{at}"].font = Font(name="Arial", size=9, bold=id != "eps_adjusted_with_depreciation")
        ws[f"H{at}"].alignment = Alignment(wrap_text=True, horizontal="center", vertical="top")
    colour_words(ws, f"H{verdicts}:H{at}", {MET: GOOD, MET_OWN: UNSURE, MET_BOTH: GOOD, NOT_MET: BAD, CLAIMED: UNSURE})
    words_only('="The release gives no number for a significant rise. A promise per share counts as met if 2024 beats both 2022 and our '
               'forecast, from 2021 documents, for Rogers without Shaw. Against that forecast, 2024 came out at "'
               '&TEXT([Forecast!alone_eps@=H],"+0%;-0%")&" for reported earnings per share, "'
               '&TEXT([Forecast!alone_eps_adjusted@=H],"+0%;-0%")&" adjusted, and "'
               '&TEXT([Forecast!alone_cash_flow_per_share@=H],"+0%;-0%")&" for cash flow per share."', 2)

    # ---- did the saving show up
    by_peer = ["D", "E", "F"]
    everywhere = [*by_peer, "G"]
    bar(["", "Did the saving show up in 2024?", "If costs had moved as at:", "BCE", "TELUS", "Average", "No peers", ""])
    costs = f"-{rogers('operating_costs', 2022)}+{shaw('revenue_wireline')}-{shaw(EBITDA + '_wireline')}"
    add("combined_costs_2022", "Costs in 2022: Rogers plus Shaw's cable business", M, {c: f"={costs}" for c in everywhere},
        lines=2, note="Leaves out all of Shaw's wireless. Shaw Mobile stayed, so 2024 carries some costs that 2022 doesn't")
    add("cost_growth", "Cost growth from 2022 to 2024", "ratio",
        {**{c: f"=[Peers!cost_growth@={c}]" for c in by_peer}, "G": (0, '0.0%')}, PERCENT, lines=2,
        note="TELUS's costs include LifeWorks, bought in September 2022")
    add("expected_costs", "What those costs would have been in 2024", M,
        {c: "=[combined_costs_2022]*(1+[cost_growth])" for c in everywhere})
    add("actual_costs", "What Rogers spent in 2024", M, {c: f"=-{rogers('operating_costs', 2024)}" for c in everywhere})
    add("cost_test", "Cost test: costs that didn't show up", M, {c: "=[expected_costs]-[actual_costs]" for c in everywhere},
        total=True, lines=2,
        # one digit of percent: below a tenth of what Rogers reported
        note=f'="Rogers reported "&TEXT({SYNERGIES},"#,##0")&". With BCE alone the test gives "&{millions("[cost_test@=D]")}'
             f'&IF(AND([cost_test@=D]>=0,LEN(INT(100*[cost_test@=D]/{SYNERGIES}))=1),", almost nothing","")')
    margin_2022 = (f"({rogers(EBITDA, 2022)}+{shaw(EBITDA + '_wireline')})/({rogers('revenue', 2022)}+{shaw('revenue_wireline')})")
    margin_2024 = f"{rogers(EBITDA, 2024)}/{rogers('revenue', 2024)}"
    add("margin_test", "Margin test: profit margin gained beyond the peers, in dollars", M,
        {c: f"=({margin_2024}-{margin_2022}-[Peers!margin_change@={c}])*{rogers('revenue', 2024)}" for c in by_peer}, total=True, lines=2,
        note="Change in adjusted EBITDA margin less the peers' change, times 2024 revenue")
    add("saving_verdict", "Verdict on the average, and by each peer alone", "",
        {c: (saving_word("[cost_test]", "[margin_test]"), None) for c in by_peer}, total=True, lines=2,
        note="Visible: both tests reach the promise. Partly: both are above 0. Only the average is the verdict")
    colour_words(ws, f"D{at}:F{at}", {VISIBLE: GOOD, PARTLY: UNSURE, HIDDEN: BAD})

    # ---- what was paid
    bar(["", "What was paid", "", "Total", "", "", "", ""])
    owed = f"-({bought('short_term_borrowings')}+{bought('long_term_debt_current')}+{bought('long_term_debt')})"
    add("net_cash_paid", "Cash for the shares, less the cash from selling Freedom Mobile", M, {"D": f"={bought('net_cash_paid')}"},
        lines=3, note=f'="Freedom Mobile, most of Shaw\'s wireless business, was sold for $"&TEXT({FREEDOM_PRICE}/1000,"0.00")'
                      f'&" billion including debt: "&TEXT({bought("freedom_proceeds")},"#,##0")&" in cash. Shaw Mobile, about "'
                      f'&TEXT({KEPT},"#,##0")&" customers, stayed with Rogers"')
    add("share_consideration", "Rogers shares given to the Shaw family", M, {"D": f"={bought('share_consideration')}"})
    add("shaw_borrowings", "Shaw's borrowings, taken on", M, {"D": f"={owed}"})
    add("shaw_leases", "Shaw's leases, taken on", M,
        {"D": f"=-({bought('lease_liabilities_current')}+{bought('lease_liabilities')})"})
    add("shaw_costs", "Costs of buying and joining the companies, 2021 to 2024", M,
        {"D": f"=-({'+'.join(COSTS)})"},
        note="Before tax, while the profit below is after tax")
    add("price_paid", "Total paid", M, {"D": "=SUM([net_cash_paid]:[shaw_costs])"}, total=True, lines=2,
        note=f'="Leaves out "&TEXT(-{CONSENT},"#,##0")&" of fees Rogers paid to keep the Shaw financing when closing slipped"')

    # ---- was it earned back
    bar(["", "Was the price earned back in 2024?", "If profit had grown as at:", "BCE", "TELUS", "Average", "", ""])
    add("rogers_alone_ebitda", "Rogers without the deal: 2022 adjusted EBITDA at the peers' growth", M,
        {c: f"={rogers(EBITDA, 2022)}*(1+[Peers!ebitda_growth@={c}])" for c in by_peer})
    add("extra_ebitda", "Extra adjusted EBITDA from the deal", M, {c: f"={rogers(EBITDA, 2024)}-[rogers_alone_ebitda]" for c in by_peer})
    add("shaw_depreciation", "Less depreciation of Shaw's cable business", M,
        {c: (f"=-{shaw('depreciation_amortization')}*{shaw('revenue_wireline')}/({shaw('revenue_wireline')}"
             f"+{shaw('revenue_wireless')})") for c in by_peer}, note="Fiscal 2022 total, by share of segment revenue. An estimate")
    add("extra_profit", "Extra profit, after tax", M, {c: f"=([extra_ebitda]-[shaw_depreciation])*(1-{RATE})" for c in by_peer})
    add("price", "Total paid", M, {c: "=[price_paid@=D]" for c in by_peer})
    add("deal_return", "Return on the deal", "ratio", {c: "=[extra_profit]/[price]" for c in by_peer}, PERCENT, True)
    add("deal_return_full_depreciation", "The same, after all the depreciation on what was bought", "ratio",
        {c: f"=([extra_ebitda]-[shaw_depreciation]+{UPLIFT})*(1-{RATE})/[price]" for c in by_peer}, PERCENT, True, lines=2,
        note=f'="Added later. Takes off "&TEXT(-{UPLIFT},"#,##0")&" more depreciation, on the extra value '
             'Rogers gave Shaw\'s assets"')
    add("deal_return_outage", "The first, without the July 2022 outage credits", "ratio",
        {c: f"=({rogers(EBITDA, 2024)}-({rogers(EBITDA, 2022)}+{OUTAGE})*(1+[Peers!ebitda_growth@={c}])-[shaw_depreciation])*(1-{RATE})/[price]"
         for c in by_peer}, PERCENT, lines=2,
        note=f'="Added later. Adds "&TEXT({OUTAGE},"#,##0")&" of credits back to 2022, which lifts Rogers without the deal"')
    add("deal_return_consent_fees", "The first, with the financing fees in the price", "ratio",
        {c: f"=[extra_profit]/([price]-{CONSENT})" for c in by_peer}, PERCENT, note=f'="Added later. Adds "&TEXT(-{CONSENT},"#,##0")&" to the price"')
    low, high = "[fact:CIBC.wacc_low.2021-03-12]", "[fact:CIBC.wacc_high.2021-03-12]"
    verdict_note = (f'=IF({against("deal_return_outage")}=[return_against_capital@=F],"The planned verdict. Holds","The planned verdict, but '
                    f'only just")&": "&{percent("deal_return")}&" becomes "&{percent("deal_return_outage")}&" without the 2022 '
                    f'outage credits, "&{against("deal_return_outage")}&IF({against("deal_return_outage")}="inside the range",""," the range")')
    add("return_against_capital", "First return, against the cost of capital", "",
        {c: (f"={against('deal_return', c)}", None) for c in by_peer}, total=True, lines=2, note=verdict_note)
    add("full_return_against_capital", "The same after all the depreciation", "",
        {c: (f"={against('deal_return_full_depreciation', c)}", None) for c in by_peer}, total=True, note="Added later")
    add("cost_of_capital_low", "Cost of capital, low end", "ratio", {"D": f"={low}"}, PERCENT, note="CIBC's range at the announcement")
    add("cost_of_capital_high", "Cost of capital, high end", "ratio", {"D": f"={high}"}, PERCENT)
    add("model_return_on_deal", "To compare: the return our model from 2021 documents gave for 2024", "ratio",
        {"D": "=[Returns!return_on_deal@2024E]"}, PERCENT, note="With all of Shaw's wireless business")
    add("borrowing_rate_2024", "To compare: what Rogers paid on its debt in 2024", "ratio",
        {"D": f"={rogers('average_borrowing_rate', 2024)}"}, PERCENT, note="Before tax")

    # ---- added later
    bar(["", "Added later, not used for any verdict", "", "BCE", "TELUS", "Average", "No peers", ""])
    cable_costs = (f"(-{rogers('operating_costs_cable', 2022)}+{shaw('revenue_wireline')}-{shaw(EBITDA + '_wireline')})")
    add("cable_cost_test", "Cost test on the cable business alone", M,
        {c: f"={cable_costs}*(1+[cost_growth])+{rogers('operating_costs_cable', 2024)}" for c in everywhere})
    cable_2022 = (f"({rogers(EBITDA + '_cable', 2022)}+{shaw(EBITDA + '_wireline')})"
                  f"/({rogers('revenue_cable', 2022)}+{shaw('revenue_wireline')})")
    cable_2024 = f"{rogers(EBITDA + '_cable', 2024)}/{rogers('revenue_cable', 2024)}"
    add("cable_margin_test", "Margin test on the cable business alone", M,
        {c: f"=({cable_2024}-{cable_2022}-[Peers!margin_change@={c}])*{rogers('revenue_cable', 2024)}" for c in by_peer},
        note="The peers' figures cover all of telecom, not cable alone")
    with_outage = (f"({rogers(EBITDA, 2022)}+{shaw(EBITDA + '_wireline')}+{OUTAGE})"
                   f"/({rogers('revenue', 2022)}+{shaw('revenue_wireline')}+{OUTAGE})")
    add("margin_test_outage", "Margin test without the July 2022 outage credits", M,
        {c: f"=({margin_2024}-{with_outage}-[Peers!margin_change@={c}])*{rogers('revenue', 2024)}" for c in by_peer},
        note=f'="Adds back "&TEXT({OUTAGE},"#,##0")&" of credits that lowered 2022 revenue"')
    media = f"[later:Rogers.{EBITDA}_media.FY{{}}.RCI_AR25]"
    ebitda_2025 = f"{rogers(EBITDA, 2025)}-({media.format(2025)}-{media.format(2024)})"
    add("deal_return_2025", "Return on the deal in 2025, with Rogers alone held at 2024", "ratio",
        {c: f"=({ebitda_2025}-[rogers_alone_ebitda]-[shaw_depreciation])*(1-{RATE})/([price]-{rogers('shaw_costs', 2025)})"
         for c in by_peer}, PERCENT, lines=3,
        note=f'="Rogers alone is held at 2024. In 2025 the peers grew "&TEXT({GREW_2025},"0.0%")&" on average, so this "'
             f'&IF({GREW_2025}>0,"is a little too high","isn\'t too high for that")&". Leaves out the change in Media, which took in '
             'MLSE in July 2025"')

    months = f"(1+INT([later:{CLOSED}])-[later:{CLOSED}])"  # the part of 2023 left after closing: 9 months of 12
    add("deal_return_new_depreciation", "Return on the deal in 2024, with Shaw's property at its closing-date value", "ratio",
        {c: f"=([extra_ebitda]+{bought('depreciation_since_closing_2023')}/{months})*(1-{RATE})/[price]" for c in by_peer}, PERCENT,
        lines=2, note=f'="Property only: depreciation of "&TEXT(-{bought("depreciation_since_closing_2023")}'
                      f'/{months},"#,##0")&" a year. Amortization of the customer relationships isn\'t in it"')

    # ---- more decimals where a rounded figure would contradict its verdict
    def at_row(id, column):
        return f"{column}{book.at['Receipt', id]}"

    for id in ("eps_reported", "eps_adjusted", "eps_adjusted_with_depreciation", "cash_flow_per_share"):
        change, figure, alone = (at_row(id, c) for c in "EFG")
        more_decimals(ws, change, f"AND({change}<>0,ROUND({change}*1000,0)=0)", "+0.000%;-0.000%")
        more_decimals(ws, f"{figure}:{alone}", f"AND(${figure}<>${alone},ROUND(${figure}*100,0)=ROUND(${alone}*100,0))", '"$"0.0000')
    low, high = (f"${c[0]}${c[1:]}" for c in (at_row("cost_of_capital_low", "D"), at_row("cost_of_capital_high", "D")))
    for id in ("deal_return", "deal_return_full_depreciation", "deal_return_outage"):
        cell = at_row(id, "D")
        more_decimals(ws, f"{cell}:{at_row(id, 'F')}", f"OR(AND({cell}<{low},ROUND({cell}*1000,0)/1000>={low}),"
                      f"AND({cell}>{high},ROUND({cell}*1000,0)/1000<={high}))", "0.000%")
    promise = f"$D${book.at['Receipt', 'synergies']}"
    for id in ("cost_test", "margin_test"):
        cell = at_row(id, "D")
        more_decimals(ws, f"{cell}:{at_row(id, 'F')}", EDGE.format(cell).replace("[synergies@=D]", promise), "#,##0.00;(#,##0.00)")

    # ---- limits
    bar(["", "What this can't show", "", "", "", "", "", ""])
    words_only("One deal and two peers isn't an experiment. We can say what the accounts show and whether it fits the claim, not what "
               "would have happened without the merger.")
    words_only("The two peers disagree. TELUS bought LifeWorks in September 2022, which lifts its costs and makes Rogers look better on the "
               "cost test, so read BCE alone too.")
    words_only("A saving can be real and still be hidden by inflation, new spending or lost revenue. We can't see what the company "
               "counted as a saving, or whether customers paid for it.")

    # ---- checks
    bar(["", "Checks", "", "value", "tolerance", "pass", "", ""])
    first = at + 1
    for id, label, formula in receipt_check_rows():
        add(id, label, "", {"D": (formula, "0.0000"), "E": ("=1/1000", "0.000"),
                            "F": (f"=IF(ISNUMBER([{id}@=D]),IF(ABS([{id}@=D])<=[{id}@=E],1,0),0)", "0")},
            lines=2 if len(label) > 96 else 1)
        ws.merge_cells(f"B{at}:C{at}")
    add("receipt_checks", "Every check passes", "", {"F": (f"=IF(SUM(F{first}:F{at})=ROWS(F{first}:F{at}),1,0)", "0")}, total=True)
    colour_words(ws, f"F{first}:F{at}", {1: GOOD, 0: BAD})

    write_answer(book, ws)


def write_answer(book, ws):
    """The first thing a reader sees. Every word that depends on a figure is chosen by a formula."""
    def place(row):
        """Where a return stands. "Well" is further out than the range is wide; "near" is within a quarter of an end."""
        r, low, high = f"[{row}@=F]", "[cost_of_capital_low@=D]", "[cost_of_capital_high@=D]"
        inside = (f'CHOOSE(1+ROUND(({r}-{low}+{r}-{low})/({high}-{low}),0),"near the low end of ","in the middle of ","near the high end of ")')
        return (f'IF({r}<{low}-({high}-{low}),"well below ",IF({r}<{low},"just below ",IF({r}<={high},{inside},'
                f'IF({r}>{high}+({high}-{low}),"well above ","just above "))))')

    def billions(value):
        """One decimal, or two where one would put a figure at 0 or at the promise when it isn't there."""
        v, promise = f"{value}/1000", "[synergies@=D]/1000"
        away, inward = f"IF(ROUND({v},1+1)=0,SIGN({v})/100,{v})", f"INT(100*{v})/100"
        return (f'IF(AND({v}<>0,ROUND({v},1)=0),TEXT({away},"$0.00;-$0.00"),IF(AND({v}<{promise},ROUND({v},1)>={promise}),'
                f'TEXT({inward},"$0.00"),TEXT({v},"$0.0;-$0.0")))')

    results = "[cost_test@=D],[cost_test@=E],[margin_test@=D],[margin_test@=E]"
    least, most = f"MIN({results})", f"MAX({results})"
    promised, got = (f'"$"&[synergies@={c}]/1000&" billion a year of savings' for c in "DE")
    said = (f'IF([synergies@=E]>=[synergies@=D],"Rogers promised more than "&{promised} and reported $"&[synergies@=E]/1000&" billion, but no '
            f'filing lets us check it. ","Rogers reported "&{got}, less than it promised. ")')
    seen = (f'"Compared with two rivals, our tests on its 2024 accounts show "&IF({most}<=0,"no saving on either test. ","between "&IF({least}<=0,'
            f'"nothing",{billions(least)})&" and "&{billions(most)}&" billion, depending on the rival and the test. ")')
    cost = ('[cost_of_capital_low@=D]*100&"% to "&[cost_of_capital_high@=D]*100&"% that Shaw\'s bank CIBC estimated investors wanted in 2021. "')
    paid = (f'"The deal earned about "&{percent("deal_return")}&" on its price in 2024, "&{place("deal_return")}&"the "&{cost}'
            f'&"After all the depreciation on what it bought, it earned about "&{percent("deal_return_full_depreciation")}&", "'
            f'&{place("deal_return_full_depreciation")}&"that range."')
    averages = (f'"The averages are "&{billions("[cost_test@=F]")}&" billion on costs and "&{billions("[margin_test@=F]")}&" billion on '
                f'margin. Against BCE alone, the cost test shows "&{millions("[cost_test@=D]", "$")}&" million and the return is "'
                f'&{percent("deal_return", "D")}&". Against TELUS alone, "&{millions("[cost_test@=E]", "$")}&" million and "'
                f'&{percent("deal_return", "E")}&"."')
    warning = 'IF([receipt_checks@=F]=1,"","CHECKS FAIL: don\'t use these figures. ")'
    # The averages are a second line in the same cell, because row 3 holds the plain headers.
    book.put(ws, "B2", f"={warning}&{said}&{seen}&{paid}&CHAR(10)&{averages}", wrap=True)
    ws["B2"].font = Font(name="Arial", size=11, bold=True)
    ws.merge_cells("B2:I2")
    ws.row_dimensions[2].height = 64
    book.put(ws, "F1", "Not investment advice. Not connected to Rogers or Shaw.", color=GREY_TEXT, align="right")
    ws.merge_cells("F1:I1")


def receipt_check_rows():
    """Each one reaches the figure by another road than the row it tests."""
    def mean_gap(sheet, *ids):
        return "+".join(f"ABS([{sheet}{i}@=F]-([{sheet}{i}@=D]+[{sheet}{i}@=E])/COUNT([{sheet}{i}@=D],[{sheet}{i}@=E]))" for i in ids)

    parts = "-".join(bought(i) for i in ("short_term_borrowings", "long_term_debt_current", "long_term_debt",
                                         "lease_liabilities_current", "lease_liabilities", "bank_advances"))
    years = tuple(RCI)
    costs = "-".join(COSTS)
    wireline = f"{shaw(EBITDA + '_wireline')}"
    return [
        ("check_averages", "Averages less the mean of BCE and TELUS, in every table",
         "=" + mean_gap("", "cost_test", "margin_test", "rogers_alone_ebitda", "extra_ebitda", "extra_profit", "deal_return",
                        "deal_return_full_depreciation", "deal_return_outage", "deal_return_consent_fees", "deal_return_new_depreciation",
                        "cable_cost_test", "cable_margin_test", "margin_test_outage", "deal_return_2025")
         + "+" + mean_gap("Peers!", "cost_growth", "ebitda_growth", "margin_change")),
        ("check_price", "Total paid less the purchase note: price and debt, less Freedom Mobile, plus costs",
         f"=[price@=F]-({bought('consideration')}-{parts}-{bought('freedom_proceeds')}-{costs})"),
        ("check_ebitda", "Rogers' adjusted EBITDA less revenue and operating costs, 2022 to 2025",
         "=" + "+".join(f"ABS([Forecast!actual_ebitda@={c}]-{rogers('revenue', y)}-{rogers('operating_costs', y)})"
                        for c, y in zip("DEFG", years, strict=True))),
        ("check_cost_test", "Each cost test less the one without peers and the peers' growth",
         "=" + "+".join(f"ABS([cost_test@={c}]-[cost_test@=G]-[combined_costs_2022@=G]*[Peers!cost_growth@={c}])" for c in "DEF")
         + f"+ABS([cost_test@=G]-({rogers('operating_costs', 2024)}-{rogers('operating_costs', 2022)}"
           f"+{shaw('revenue_total')}-{shaw('revenue_wireless')}-{shaw('revenue_eliminations')}-{wireline}))"),
        ("check_margin_test", "Each margin test less adjusted EBITDA beyond 2022's margin and the peers' change",
         "=" + "+".join(f"ABS([margin_test@={c}]-({rogers(EBITDA, 2024)}-{rogers('revenue', 2024)}*([Peers!margin_change@={c}]"
                        f"+1-[combined_costs_2022@={c}]/({rogers('revenue', 2022)}+{shaw('revenue_wireline')}))))" for c in "DEF")),
        ("check_return", "Return times price, less extra profit rebuilt from the peers' growth",
         "=" + "+".join(f"ABS([deal_return@={c}]*[price_paid@=D]-({rogers(EBITDA, 2024)}-{rogers(EBITDA, 2022)}"
                        f"*(1+[Peers!ebitda_growth@={c}])-[shaw_depreciation@={c}])*(1-{RATE}))" for c in "DEF")),
        ("check_full_return", "Return after all depreciation, less the return and what the extra depreciation costs it",
         "=" + "+".join(f"ABS([price_paid@=D]*([deal_return_full_depreciation@={c}]-[deal_return@={c}])-{UPLIFT}*(1-{RATE}))"
                        for c in "DEF")),
        ("check_outage", "Return without the outage credits, less the return and what the credits cost it",
         "=" + "+".join(f"ABS([price_paid@=D]*([deal_return_outage@={c}]-[deal_return@={c}])+{OUTAGE}*(1+[Peers!ebitda_growth@={c}])*(1-{RATE}))"
                        for c in "DEF")),
        ("check_consent_fees", "Return with the financing fees times its price, less the return times the price",
         "=" + "+".join(f"ABS([deal_return_consent_fees@={c}]*([price_paid@=D]-{CONSENT})-[deal_return@={c}]*[price_paid@=D])" for c in "DEF")),
        ("check_eps", "Adjusted earnings per share less Rogers' own, times shares, against the extra depreciation",
         (f"=ABS({rogers('weighted_shares_basic', 2024)}*([eps_adjusted_with_depreciation@=F]-[eps_adjusted@=F])-{UPLIFT}*(1-{RATE}))"
         f"+ABS([eps_adjusted_with_depreciation@=F]-{rogers('adjusted_eps_basic', 2022)}*(1+[eps_adjusted_with_depreciation@=E]))")),
        ("check_new_return", "Return with property at closing value: differs from the first only by depreciation",
         "=" + "+".join(f"ABS(([deal_return@={c}]-[deal_return_new_depreciation@={c}])*[price_paid@=D]"
                        f"+({bought('depreciation_since_closing_2023')}/(1+INT([later:{CLOSED}])-[later:{CLOSED}])"
                        f"+[shaw_depreciation@={c}])*(1-{RATE}))" for c in "DEF")),
        ("check_peers", "Peers' growth over two years, less 2024 over 2022 where both reports print the same 2023",
         "=" + "+".join(f"ABS((1+[Peers!{g}@={c}])*[Peers!{n}_2022_in_23_report@={c}]*[Peers!{n}_2023_in_24_report@={c}]"
                        f"/[Peers!{n}_2023_in_23_report@={c}]-[Peers!{n}_2024_in_24_report@={c}])"
                        for g, n in (("cost_growth", "costs"), ("ebitda_growth", EBITDA)) for c in "DE")),
        ("check_forecast", "Forecast without wireless, less Rogers, Shaw's cable business and the synergies",
         ("=ABS([Forecast!ebitda@=E]-[Rogers!ebitda@2024E]-[Shaw!ebitda_wireline@2024E]-[ProForma!synergies@2024E])"
         "+ABS([Forecast!revenue@=E]-[Rogers!revenue@2024E]-[Shaw!revenue_wireline@2024E]-[Shaw!revenue_eliminations@2024E])"
         "+ABS([Forecast!operating_costs@=E]-[Forecast!revenue@=E]+[Forecast!ebitda@=E])")),
        ("check_bce", "BCE's revenue less its costs, less its adjusted EBITDA, all as printed, in every year used",
         "=" + "+".join(f"ABS([Peers!revenue_{y}_in_{n}_report@=D]+[later:BCE.operating_costs.FY{y}.BCE_AR{n}]-[Peers!{EBITDA}_{y}_in_{n}_report@=D])"
                        f"+ABS([Peers!revenue_{y}_in_{n}_report@=D]-[Peers!costs_{y}_in_{n}_report@=D]-[later:BCE.{EBITDA}.FY{y}.BCE_AR{n}])"
                        for y, n in ((2022, 23), (2023, 23), (2023, 24), (2024, 24)))),
        ("check_earnings", "Rogers' earnings per share less income over shares, to the cent, reported and adjusted, 2022 to 2024",
         "=" + "+".join(f"ABS([Forecast!{row}@={c}]-ROUND(100*{rogers(income, y)}/{rogers('weighted_shares_basic', y)},0)/100)"
                        for row, income in (("actual_eps", "net_income"), ("actual_eps_adjusted", "adjusted_net_income"))
                        for c, y in zip("DEF", years, strict=False))),
        ("check_cash_flow", "Rogers' cash flow per share times shares, less its operating cash flow, 2022 to 2025",
         "=" + "+".join(f"ABS([Forecast!actual_cash_flow_per_share@={c}]*{rogers('weighted_shares_basic', y)}-{rogers('operating_cash_flow', y)})"
                        for c, y in zip("DEFG", years, strict=True))),
        ("check_alone", "Our forecasts without Shaw times Rogers' shares, less its forecast net income and cash flow for 2024",
         "=" + "+".join(f"ABS([{row}@=G]*[Rogers!shares@2024E]-[Rogers!{total}@2024E])" for row, total in (
             ("eps_reported", "net_income"), ("eps_adjusted", "net_income"), ("eps_adjusted_with_depreciation", "net_income"),
             ("cash_flow_per_share", "cfo")))),
        ("check_2024", "The two tables on Forecast show the same 2024",
         "=" + "+".join(f"ABS([Forecast!{row}@=F]-[Forecast!actual_{row}@=F])" for row in (
             "revenue", "ebitda", "margin", "eps", "eps_adjusted", "leverage", "return_on_capital"))),
        # Both have to be typed: a live sum in place of the total would always agree.
        ("check_results", "The figures on Results less their total when this file was built, both typed",
         "=ABS(SUM([Results!$first_figure]:[Results!$last_figure])-[Results!$control_total])"
         + "+SUMPRODUCT(_xlfn.ISFORMULA([Results!$first_figure]:[Results!$control_total])*1)"),
        *((f"check_formulas_{name.lower()}", f"Cells on {name} that should hold a formula and don't", f"=<formulas on {name}>")
          for name in FORMULA_SHEETS),
        ("check_scenario", "The live scenario less 1, as announced", "=[Scenarios!$selector]-1"),
        ("check_frozen", "The announcement-day checks pass; tax rate, promise and cost of capital agree with other 2021 inputs",
         f"=ABS([Checks!all_checks@=E]-1)+ABS({RATE}-[fact:CIBC.tax_rate.2021-03-12])"
         + f"+ABS({PROMISE.format('promise_synergies')}-[as:synergy.run_rate])"
         + "+MAX([fact:CIBC.wacc_low.2021-03-12]-[fact:CIBC.wacc.2021-03-12],0)"
         + "+MAX([fact:CIBC.wacc.2021-03-12]-[fact:CIBC.wacc_high.2021-03-12],0)"),
    ]


# ---------------------------------------------------------------- Results

GROUPS = {"income": "income statement", "balance": "balance sheet", "cash_flow": "cash flow", "segment_later": "segments",
          "key_figures": "key figures", "shares": "shares", "notes": "notes", "leverage": "leverage", "claims": "what it reported",
          "integration": "costs of the Shaw deal", "purchase": "purchase note", "segment": "segments", "ratings": "credit ratings",
          "telecom_segment": "telecom segment", "terms": "closing"}


def later_id(row):
    return f"{row['entity']}.{row['line']}.{row['period']}.{row['doc_id']}"


def write_results(book):
    """Only the figures that a formula on the other new sheets uses, in the order of data/facts_later.csv."""
    used = {i for ws, _, text, _ in book.pending if ws.title in NEW_SHEETS
            for i in re.findall(r"\[(?:later|title|page|period):([^\]]+)\]", text)}
    facts = [f for f in read("facts_later.csv") if later_id(f) in used]
    assert len(facts) == len(used), used - {later_id(f) for f in facts}
    documents = {s["doc_id"]: s for s in read("sources.csv")}
    ws = book.sheet("Results", "What was reported later", "Every later figure this workbook uses, with its page. The only typed "
                    "numbers outside Inputs. The last part of an id is the report.",
                    [50, 40, 22, 13, 12, 10, 10, 8, 44, 62], "A5")
    book.header(ws, 4, ["Row id", "", "Unit", "Value", "Period", "PDF page", "Printed page", "Link", "Document", "Note"])
    for column in "IJ":
        ws[f"{column}4"].alignment = Alignment(vertical="top", horizontal="left", indent=1)
    ws.row_dimensions[4].height = 26
    at, group = 4, None
    for fact in facts:
        if group != (fact["entity"], fact["statement"]):
            group = fact["entity"], fact["statement"]
            at += 1
            section(book, ws, at, f"{group[0]}: {GROUPS[group[1]]}", "J")
        at += 1
        id, value, document = later_id(fact), number(fact["value"]), documents[fact["doc_id"]]
        book.put(ws, f"A{at}", id, color="808080")
        book.put(ws, f"B{at}", words(fact["line"]))
        book.put(ws, f"C{at}", fact["unit"], color="808080")
        fmt = "0.00" if fact["unit"] == "year" else fact_format(fact["line"], fact["unit"], value)
        book.put(ws, f"D{at}", value, fmt, color=BLUE)
        book.put(ws, f"E{at}", fact["period"], align="right")
        book.put(ws, f"F{at}", int(fact["pdf_page"]), "0", align="right", color=BLUE)
        printed = fact["printed_page"]
        book.put(ws, f"G{at}", int(printed) if printed.isdigit() else printed, align="right")
        link = book.put(ws, f"H{at}", "Open", align="right")
        link.hyperlink = f"{document['url']}#page={fact['pdf_page']}"
        link.font = Font(name="Arial", size=9, color=BLUE, underline="single")
        book.put(ws, f"I{at}", document["title"], indent=1)
        book.put(ws, f"J{at}", fact["note"], color=GREY_TEXT, wrap=True, indent=1)
        ws.row_dimensions[at].height = 12.5 * (1 + len(fact["note"]) // 72)
        for kind, column in (("later", "D"), ("title", "I"), ("page", "F"), ("period", "E")):
            book.inputs[f"{kind}:{id}"] = f"Results!${column}${at}"
    book.at["Results", "first_figure"], book.at["Results", "last_figure"] = 5, at
    at += 2
    book.at["Results", "control_total"] = at
    book.put(ws, f"A{at}", "control_total", color="808080")
    book.put(ws, f"B{at}", "Total of the figures above, stored when this file was built", bold=True)
    book.put(ws, f"D{at}", sum(number(f["value"]) for f in facts), "#,##0.000;(#,##0.000)", True, BLUE)


def count_typed_over(book, name):
    """A formula that counts the cells on a sheet that should hold a formula and don't.

    Left out: its own row, and the two cells that depend on it, the total of the checks and the top line."""
    ws, cells = book.wb[name], {}
    own = book.at["Receipt", f"check_formulas_{name.lower()}"], book.at["Receipt", "receipt_checks"]
    for sheet, ref, _, _ in book.pending:
        cell = ws[ref]
        if sheet is ws and not (name == "Receipt" and (cell.row in own or ref == "B2")):
            cells.setdefault(cell.column_letter, set()).add(cell.row)
    runs = {}
    for column in sorted(cells):
        for start in sorted(r for r in cells[column] if r - 1 not in cells[column]):
            end = start
            while end + 1 in cells[column]:
                end += 1
            runs.setdefault((start, end), []).append(column)
    blocks = []
    for (start, end), columns in runs.items():
        for column in columns:
            if blocks and blocks[-1][1:] == [chr(ord(column) - 1), start, end]:
                blocks[-1][1] = column
            else:
                blocks.append([column, column, start, end])
    return "+".join(f"SUMPRODUCT(1-_xlfn.ISFORMULA({name}!${a}${start}:${b}${end}))" for a, b, start, end in blocks)


def build():
    book = announcement_book()
    write_receipt(book)
    write_forecast(book)
    write_peers(book)
    write_results(book)
    counts = {f"<formulas on {name}>": count_typed_over(book, name) for name in FORMULA_SHEETS}
    book.pending = [(ws, ref, re.sub("<formulas on .*>", lambda m: counts[m[0]], text), color) for ws, ref, text, color in book.pending]
    book.finish()
    for position, name in enumerate(NEW_SHEETS):
        sheet = book.wb[name]
        book.wb.move_sheet(sheet, position - book.wb.sheetnames.index(name))
    book.wb.active = 0
    for sheet in book.wb:
        sheet.sheet_view.tabSelected = sheet.title == NEW_SHEETS[0]
    return book.wb


if __name__ == "__main__":
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    build().save(OUTPUT)
    print(f"Wrote {OUTPUT}. Now run scripts/excel.py on it: the values are still empty.")
