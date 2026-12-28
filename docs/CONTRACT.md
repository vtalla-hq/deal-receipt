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

## Inputs format
- A fact's id is `entity.line.period`, for example `Shaw.goodwill.FY2020`.
- `data/assumptions.csv`: `id, period, value, unit, numerator, denominator, reason`. If `value` is empty the assumption is a historical ratio: the sum of the numerator facts over the sum of the denominator facts (`+` and `-` join ids), and the workbook computes it live. `period` is a year or `all`.
- `data/scenarios.csv`: levers by scenario. Levers are added to or multiply an assumption, as their name says.

## Layout rules
- Every calculation sheet has a stable row id in column A, a label in B, a unit in C, and years from D on, with the year headers (`2019A` ... `2027E`) in row 4. The checker finds a number by sheet, row id and year, never by cell address. A single-value row puts its value in D.
- `Inputs` holds facts, assumptions and scenarios. No other sheet has a typed number, except years, 0, 1 and unit conversions such as 1,000,000.
- Blue text for inputs, black for formulas, green for links to another sheet. Formulas are the same across a row.

## The model
General
- Rogers years are calendar years. Shaw's year ends August 31; Shaw FY2020 stands in for calendar 2020, a four-month mismatch we accept and state.
- History 2019A and 2020A, forecast 2021E to 2027E.
- Assumed close: the opening of 2022, the start of the company's "first half of 2022". Year 1 after closing is 2022E.
- `t` is the scenario's tax rate. Interest uses opening balances, so nothing is circular.
- Growth and margin levers in the live scenario are added to every forecast year of both companies.

One company standing alone (`Rogers`, `Shaw`). Printed lines are grouped into: cash; working assets (all other current assets); fixed assets (property, plant and equipment with right-of-use assets); intangibles; investments; other long-term assets (everything else long-term, with Shaw's deferred tax asset and contract assets); goodwill; debt (short-term borrowings and long-term debt, both parts); leases (both parts); working liabilities (all other current liabilities); other long-term liabilities; deferred tax; equity (with non-controlling interests).
- Revenue grows by the assumption. Shaw's wireline and wireless are forecast apart; intersegment eliminations stay at the 2020 share of revenue.
- Adjusted EBITDA is revenue times the margin assumption. Depreciation and amortization, and capital spending, are a share of revenue.
- Working assets and working liabilities move in proportion to revenue.
- Interest is opening debt times the debt rate plus opening leases times the lease rate. No interest is earned on cash.
- Tax is `t` times pretax income, all paid in cash.
- Fixed assets = opening + capital spending + new leases - depreciation and amortization. New leases equal lease principal repaid, so the lease balance is flat. Lease principal repaid is a share of opening leases. Intangibles, investments, goodwill, other long-term items and deferred tax stay flat.
- Dividends: Rogers pays its per-share dividend on its shares. Shaw pays common dividends per share on its common shares and its preferred dividend.
- Cash sweep: cash before financing = opening cash + operating cash flow - capital spending - lease principal - dividends. Debt changes by minimum cash minus that figure, but can't fall below 0. Closing cash follows from the cash flow statement.

DCF of Shaw
- Free cash flow = EBITDA - `t` x (EBITDA - depreciation and amortization) - capital spending - new leases - increase in net working capital. Leases count as debt, as they do in the $6 billion the release quotes, so new leases count as spending.
- Discounted to the start of 2021 at mid-year points (0.5, 1.5 ... 6.5). Cost of capital: the average of the rates rebuilt from the CIBC and TD inputs (capital asset pricing plus their size premium), plus the scenario's adjustment.
- Terminal value at the end of 2027 (discounted 7 years) by growth: 2027 free cash flow x (1+g)/(rate-g), adjusted for the mid-year point by (1+rate)^0.5. Shown next to it: the middle of the CIBC and TD terminal multiples times 2027 EBITDA, discounted 7 years with no mid-year adjustment.
- Equity value = enterprise value - debt - leases - preferred shares at redemption value + cash, at FY2020. Per share on the shares in the agreement plus options by the treasury method at the offer price.

Deal
- Cash price: $40.50 for every share outside the family, $16.20 for each family share. Share part: the fixed 23.6 million Rogers shares, at (40.50-16.20)/0.417206775 per share.
- Uses: cash to shareholders, Rogers shares, options cashed out at offer price less exercise price, preferred shares redeemed at $25, fees. Sources: Rogers shares and new debt. Rogers' spare cash has already gone to repay debt in 2021E, so no cash on hand appears.
- Purchase price for accounting = cash to shareholders + share value + options. Fees are expensed at closing against equity, with no tax relief.
- Net assets acquired = Shaw's 2021E equity - preferred shares redeemed at $25 - Shaw's old goodwill + customer relationships uplift - deferred tax on the uplift. Goodwill = price - net assets acquired.

ProForma
- Closing balance sheet: Rogers 2021E + Shaw 2021E + adjustments, one column each, and it must balance.
- 2022E on: revenue, EBITDA, capital spending, depreciation, working balances, leases and lease payments are Rogers + Shaw. EBITDA adds synergies. Integration costs are a separate line below EBITDA. Depreciation adds the amortization of the customer relationships uplift, straight-line. The deferred tax on the uplift unwinds with it and is not cash.
- Synergies in a year = run-rate x phase-in for years since closing (shifted by the scenario's delay). Integration costs = run-rate x cost multiple x timing share (shifted by the same delay).
- Three debt balances: old Rogers, old Shaw, deal debt, each with its own rate on the opening balance. Free cash repays deal debt first, then old Rogers debt. A shortfall is drawn as deal debt.
- Dividends: Rogers' per-share dividend on old plus new shares.
- Leverage = (debt + leases - cash) / adjusted EBITDA. Leverage at closing uses 2021E EBITDA of both companies, without synergies.

Accretion
- Per-share earnings of the merged company against Rogers alone. Reported, and "cash" (before uplift amortization and integration costs, both after tax).
- Without synergies: remove each year's synergies and integration costs after tax, and also the interest saved on the cash they brought in, compounding at the deal debt rate after tax. This must equal the "no synergies" scenario within 0.001 per share.

Value and return
- Enterprise value paid = equity price at $40.50 on all shares (family at $16.20 plus the share value) + options + preferred at redemption + FY2020 debt + leases - cash.
- Value of synergies = after-tax synergies less integration costs, 2022E to 2027E at the same mid-year points, then a perpetuity with no growth on the after-tax run-rate.
- Net value to Rogers = Shaw's DCF enterprise value + value of synergies - enterprise value paid - fees.
- Return on the deal = (Shaw EBITDA - Shaw depreciation and amortization + synergies) x (1-t) / (enterprise value paid + fees + integration costs so far), against the cost of capital.

## Sheets, in order
1. `Cover`: what this is, colour key, headline outputs, all-checks light, "Not investment advice. Not connected to Rogers or Shaw."
2. `Inputs`: every fact used, with id, value, unit, document, page and link; every assumption with its reason; the scenario table and the live scenario column.
3. `Rogers`, 4. `Shaw`: standalone three statements, 2019A to 2027E, Shaw with segments and free cash flow. History shows the grouping, and grouped totals equal the printed totals.
5. `DCF`, 6. `Comps` (five precedents, range, implied Shaw value per share), 7. `Deal`, 8. `ProForma`, 9. `Accretion`, 10. `Returns` (value and return).
11. `Sensitivity`: Shaw value per share by cost of capital and growth; net value to Rogers by synergies and cost of capital; first-full-synergy-year (2024E) accretion by synergies and deal debt rate. Excel data tables. A data table needs its input cell on its own sheet, so `Sensitivity` holds adders for cost of capital, growth, synergies and debt rate (all 0 at rest) that the model adds to the live scenario.
12. `Scenarios`: the scenario selector (a number, 1 = base) and an Excel data table over it: 2022E to 2024E accretion, leverage at closing and 2024E, net value, return in 2024E, largest balance error.
13. `Checks`: each check with value, tolerance and pass or fail, and one total. At least: the balance sheet in every period for Rogers, Shaw, closing and merged; closing cash against the cash flow statement; sources equal uses; grouped history against printed totals; no-synergy path; largest balance error over all scenarios.
