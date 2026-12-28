# Contract

What the workbook, the checker and the later comparison agree on. All money is CAD millions unless a cell says otherwise.

## Files
| Path | What |
|---|---|
| `data/facts_announcement.csv` | Figures printed in documents available at the announcement, with document and page |
| `data/assumptions.csv` | Judgement calls, each with its reason and the facts behind it |
| `data/scenarios.csv` | One row per scenario, one column per lever |
| `sql/` | DuckDB tables and reconciliation queries |
| `scripts/build_model.py` | Writes the workbook with live formulas |
| `model/announcement/deal_receipt_2021.xlsx` | The announcement-day workbook. Never changes after the tag `announcement-day` |
| `checker/recompute.py` | Independent recomputation in Python. Written without reading `build_model.py` |

A figure is a **fact** (printed on a page) or an **assumption** (our judgement). Nothing else may be typed into the workbook.

## The model
- Rogers years are calendar years. Shaw's year ends August 31. Shaw FY2020 stands in for calendar 2020: a four-month mismatch we accept and state.
- History 2019A and 2020A. Forecast 2021E to 2027E.
- Assumed close: the end of June 2022, the end of the window the release gives. 2022E takes half a year of Shaw.
- Interest is charged on opening balances (plus new deal debt for the part of 2022 it is outstanding), so there is no circular formula.
- Cash is the balancing item of the cash flow statement, never of the balance sheet. The balance check is assets minus liabilities minus equity, and must be 0 within 0.001.
- Any cash above the minimum repays debt; any shortfall draws debt. That rule must not be circular.

## Sheets, in order
1. `Cover`: what this is, colour key, scenario selector, headline outputs, all-checks light, "Not investment advice. Not connected to Rogers or Shaw."
2. `Inputs`: every fact used, with id, value, unit, document, page and link. Then every assumption with its reason. Then the scenario table and the live scenario column.
3. `Rogers`: standalone income statement, balance sheet, cash flow, 2019A to 2027E.
4. `Shaw`: standalone forecast, wireline and wireless shown apart, to unlevered free cash flow.
5. `DCF`: Shaw enterprise and equity value, value per share against $40.50, terminal value by growth and by multiple.
6. `Comps`: the five precedents, their range, and what it implies for Shaw.
7. `Deal`: price, sources and uses, purchase price allocation, goodwill, deal debt.
8. `ProForma`: closing balance sheet with adjustments, then the merged three statements to 2027E.
9. `Accretion`: earnings per share alone and merged, with and without synergies, reported and before the amortization of acquired intangibles.
10. `Sensitivity`: value against cost of capital and growth; accretion against synergies and cost of debt; net value of the deal against synergies and cost of capital. Live formulas, not pasted values.
11. `Scenarios`: a stored summary of each scenario, computed live side by side if practical, otherwise written by the macro.
12. `Checks`: every check with its value, tolerance and pass or fail.
