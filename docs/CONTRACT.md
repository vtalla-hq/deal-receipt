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
- `t` is the single tax rate in the assumptions, used for both companies (Rogers' own statutory rate is 26.6%). Interest uses opening balances, so nothing is circular.
- Growth and margin levers in the live scenario are added to every forecast year of both companies.

One company standing alone (`Rogers`, `Shaw`). Printed lines are grouped into: cash; working assets (all other current assets); fixed assets (property, plant and equipment with right-of-use assets); intangibles; investments; other long-term assets (everything else long-term, with Shaw's deferred tax asset and contract assets); goodwill; debt (short-term borrowings and long-term debt, both parts); leases (both parts); working liabilities (all other current liabilities); other long-term liabilities; deferred tax; equity (with non-controlling interests).
- Revenue grows by the assumption. Shaw's wireline and wireless are forecast apart; intersegment eliminations stay at the 2020 share of revenue.
- Adjusted EBITDA is revenue times the margin assumption. Depreciation and amortization, and capital spending, are a share of revenue.
- Working assets and working liabilities move in proportion to revenue.
- Interest is opening debt times the debt rate plus opening leases times the lease rate. No interest is earned on cash.
- Tax is `t` times pretax income, all paid in cash.
- Fixed assets = opening + capital spending + new leases - depreciation and amortization. New leases equal lease principal repaid, so the lease balance is flat. Lease principal repaid is a share of opening leases. Intangibles, investments, goodwill, other long-term items and deferred tax stay flat.
- Dividends: Rogers pays its per-share dividend on its FY2020 basic share count, which is held flat. Shaw pays common dividends per share on its common shares and its preferred dividend.
- Share buybacks: Shaw bought back shares between its August 2020 balance sheet and the March 2021 share count. Row `buybacks` in 2021E = -(shares at FY2020 - shares at 2021-03-12) x the assumption `shaw.buyback_price`, an estimate of what they cost. It doesn't move with the offer price. It is 0 in later years, and is paid like a dividend: out of cash and out of equity.
- Cash sweep: cash before financing = opening cash + operating cash flow - capital spending - lease principal - dividends - buybacks. Debt changes by minimum cash minus that figure, but can't fall below 0. Closing cash follows from the cash flow statement.

DCF of Shaw
- Free cash flow = EBITDA - `t` x (EBITDA - depreciation and amortization) - capital spending - new leases - increase in net working capital. Leases count as debt, as they do in the $6 billion the release quotes, so new leases count as spending.
- Valued at closing, the opening of 2022, because that is when Rogers pays. `fcf` is shown from 2021E, but only 2022E to 2027E are discounted, at mid-year points (0.5, 1.5 ... 5.5). `discount_factor` and `pv_fcf` start in 2022E. Cash earned in 2021E is already in the closing balance sheet. Cost of capital: the average of the rates rebuilt from the CIBC and TD inputs (capital asset pricing plus their size premium), plus the scenario's adjustment.
- Terminal year: capital spending plus new leases is set to depreciation and amortization, as it was in FY2020 (1,223 against 1,217), plus what it takes for fixed assets to grow with revenue. `terminal_fcf` = (2027 EBITDA - 2027 depreciation and amortization) x (1-t) - 2027 increase in net working capital - g x 2027E `fixed_assets` / (1+g), with g the growth after 2027. The division is there because the terminal value multiplies by (1+g). Without these two steps, growth would be free and the tax saving on depreciation nobody pays for would run for ever.
- Growth after 2027 is the assumption plus the scenario's growth lever.
- Terminal value at the end of 2027 (discounted 6 years) by growth: `terminal_fcf` x (1+g)/(rate-g), adjusted for the mid-year point by (1+rate)^0.5. Shown next to it: the middle of the CIBC and TD terminal multiples times 2027 EBITDA, discounted 6 years with no mid-year adjustment. `implied_growth` is the growth at which the growth method, still paying for that growth, gives the same value.
- Equity value = enterprise value - debt - leases - preferred shares at redemption value + cash, on Shaw's 2021E balance sheet. Per share on the shares in the agreement plus options by the treasury method at the offer price.
- `Comps` stays at the announcement: FY2020 EBITDA, and FY2020 debt, leases, preferred shares and cash, with the buybacks taken off cash. That figure is the row `net_debt_at_announcement`.

Deal
- Cash price: $40.50 for every share outside the family, $16.20 for each family share. Share part: the fixed 23.6 million Rogers shares, at (40.50-16.20)/0.417206775 per share.
- Uses: cash to shareholders, Rogers shares, options cashed out at offer price less exercise price (never below 0), preferred shares redeemed at $25 (counts are the facts `Shaw.preferred_shares_a.FY2020` and `Shaw.preferred_shares_b.FY2020`), fees. Sources: Rogers shares and new debt. Rogers' spare cash has already gone to repay debt in 2021E, so no cash on hand appears.
- Purchase price for accounting = cash to shareholders + share value + options. Fees are expensed at closing against equity, with no tax relief.
- Net assets acquired = Shaw's 2021E equity - preferred shares redeemed at $25 - Shaw's old goodwill + customer relationships uplift - deferred tax on the uplift. Goodwill = price - net assets acquired.
- Shaw's debt comes over at book value. That is a simplification: its fair value was 1,065 higher at FY2020. `goodwill_debt_at_fair_value` = goodwill + (fair value - book value) x (1-t) shows the effect; it changes no cash.

ProForma
- Closing balance sheet: Rogers 2021E + Shaw 2021E + adjustments, one column each, and it must balance.
- 2022E on: revenue, EBITDA, capital spending, depreciation, working balances, leases and lease payments are Rogers + Shaw. EBITDA adds synergies. Integration costs are a separate line below EBITDA. Depreciation adds the amortization of the customer relationships uplift, straight-line. The deferred tax on the uplift unwinds with it and is not cash.
- Synergies in a year = run-rate x phase-in for years since closing (shifted by the scenario's delay). Integration costs = run-rate x cost multiple x timing share (shifted by the same delay).
- Three debt balances: old Rogers, old Shaw, deal debt, each with its own rate on the opening balance. Free cash repays deal debt first, then old Rogers debt. A shortfall is drawn as deal debt.
- Dividends: Rogers' per-share dividend on old plus new shares.
- Leverage = (debt + leases - cash - Rogers' FY2020 net debt derivative assets, held flat) / adjusted EBITDA. That is Rogers' own definition, and for 2020 it must round to the 3.0 it printed. Leverage at closing uses 2021E EBITDA of both companies, without synergies.

Accretion
- Per-share earnings of the merged company against Rogers alone. Reported, and "cash" (before uplift amortization and integration costs, both after tax).
- Without synergies: remove each year's synergies and integration costs after tax, and also the interest saved on the cash they brought in, compounding at the deal debt rate after tax. This must equal the "no synergies" scenario within 0.001 per share.

Value and return
- `ev_paid` (at the announcement, to compare with the release and with other deals) = equity price at $40.50 on all shares (family at $16.20 plus the share value) + options + `net_debt_at_announcement`.
- `ev_paid_closing` (to compare with values at closing) = the same equity price and options + preferred at redemption + Shaw's 2021E debt + leases - cash.
- Value of synergies = after-tax synergies less integration costs, 2022E to 2027E at the same mid-year points from closing, then a perpetuity with no growth on the after-tax run-rate. It is the sum of `value_savings` and `value_integration` (negative).
- Net value to Rogers = Shaw's DCF enterprise value + value of synergies - `ev_paid_closing` - fees. The same with the multiple method: `net_value_multiple`, `synergies_needed_multiple`.
- Synergies needed to break even: the integration bill of the live scenario is held fixed, because half the savings doesn't mean half the bill. `synergies_needed` = -(Shaw's value - `ev_paid_closing` - fees + `value_integration`) / (`value_savings` per $1 of run-rate). The per-$1 value must also work when the live run-rate is 0.
- `extra_investment_cost`: all $6.5 billion the release promises to invest (5G, the fund and the additional $3 billion), spread evenly over five years from closing and discounted at the same mid-year points, before any tax saving. The release doesn't say how much of it is new spending, so it's left out of net value and shown beside it as the cost if all of it were new.
- Return on the deal = (Shaw EBITDA - Shaw depreciation and amortization + synergies) x (1-t) / (`ev_paid_closing` + fees + integration costs so far), against the cost of capital.

## Sheets, in order
1. `Cover`: what this is, colour key, headline outputs next to what the company announced (accretion "significant from the first year", leverage "just over 5x", payout below 30%), break-even synergies by both methods with their range, the simplifications that matter, all-checks light, "Not investment advice. Not connected to Rogers or Shaw."
2. `Inputs`: every fact used, with id, value, unit, document, page and link; every assumption with its reason; the scenario table and the live scenario column.
3. `Rogers`, 4. `Shaw`: standalone three statements, 2019A to 2027E, Shaw with segments and free cash flow. History shows the grouping, and grouped totals equal the printed totals.
5. `DCF`, 6. `Comps` (five precedents, range, implied Shaw value per share), 7. `Deal`, 8. `ProForma`, 9. `Accretion`, 10. `Returns` (value and return).
11. `Sensitivity`: Shaw value per share by cost of capital and growth; net value to Rogers by synergies and cost of capital; first-full-synergy-year (2024E) accretion by synergies and deal debt rate. Excel data tables. A data table needs its input cell on its own sheet, so `Sensitivity` holds adders for cost of capital, growth, synergies and debt rate (all 0 at rest) that the model adds to the live scenario. Two more one-way tables: net value and synergies needed, by both methods, at a cost of capital of 5.0%, base and 6.0% (the CIBC range); and 2024E accretion with and without synergies at the base deal debt rate and at Rogers' own 4.09% average rate.
12. `Scenarios`: the scenario selector (a number, 1 = base) and an Excel data table over it: 2022E to 2024E accretion, leverage at closing and 2024E, net value by both methods, return in 2024E, cost of capital, largest balance error.
13. `Checks`: each check with value, tolerance and pass or fail, and one total. At least: the balance sheet in every period for Rogers, Shaw, closing and merged; closing cash against the cash flow statement; sources equal uses; grouped history against printed totals; no-synergy path; largest balance error over all scenarios; cost of capital at least 3 points above growth; all four sensitivity adders at 0; `ev_paid` within 500 of the release's rounded $26 billion; merged revenue, EBITDA (less synergies), capital spending and depreciation equal to Rogers plus Shaw in every year. These recompute a result another way, so a typed-over formula shows:
    - both of Shaw's enterprise values, with Excel's `NPV` on the cash flows in `Shaw`;
    - `ev_paid_closing`, from the closing balance sheet's Shaw column in `ProForma`;
    - `net_value` and `net_value_multiple`, from their parts;
    - merged interest, from the opening balances and rates; merged shares; earnings per share and accretion, from net income and shares;
    - goodwill, from the closing balance sheet;
    - inputs within limits: tax rate from 0 to 50%; every interest rate from 0 to 15%; each company's EBITDA margin within 10 points of FY2020; phase-in never falling and ending at 1; integration timing adding to 1; exactly one input for each year of a yearly assumption.

## Row ids
The checker looks for these. Other rows are allowed. Costs, taxes, spending and dividends are shown as negative numbers; balances as positive numbers.

`Rogers` and `Shaw`, by year:
- Income: `revenue`, `ebitda`, `depreciation`, `restructuring`, `interest`, `other`, `pretax`, `tax`, `net_income`; `Rogers` also `shares` (millions) and `eps`. Forecast `restructuring` and `other` are 0. In history, `interest` is all finance costs and `other` is whatever else lies between EBITDA and pretax income.
- `Shaw` also: `revenue_wireline`, `revenue_wireless`, `revenue_eliminations`, `ebitda_wireline`, `ebitda_wireless`.
- Balance: `cash`, `working_assets`, `fixed_assets`, `intangibles`, `investments`, `other_assets`, `goodwill`, `total_assets`, `debt`, `leases`, `working_liabilities`, `other_liabilities`, `deferred_tax`, `equity`, `total_liabilities_equity`, `balance_check`.
- Cash flow, forecast years only: `cfo`, `change_working_capital` (inside `cfo`), `capex`, `lease_principal`, `dividends`, `buybacks` (`Shaw` only), `debt_change`, `cash_change`.

`DCF`: `fcf` 2021E to 2027E; `discount_factor`, `pv_fcf` 2022E to 2027E. Single values: `cost_of_equity_cibc`, `wacc_cibc`, `cost_of_equity_td`, `wacc_td`, `wacc`, `growth`, `terminal_fcf`, `pv_terminal_growth`, `ev_growth`, `pv_terminal_multiple`, `ev_multiple`, `net_debt_and_preferred`, `equity_value`, `diluted_shares` (millions), `value_per_share`, `value_per_share_multiple`, `implied_growth` (the growth the multiple method implies).

`Comps`: `net_debt_at_announcement`, `multiple_low`, `multiple_median`, `multiple_average`, `multiple_high`, `ebitda_base` (Shaw FY2020), `value_per_share_low`, `value_per_share_median`, `value_per_share_high`, `deal_multiple` (enterprise value paid over FY2020 EBITDA).

`Deal`: `cash_to_shareholders`, `share_value`, `options_cost`, `preferred_redemption`, `fees`, `total_uses`, `new_debt`, `total_sources`, `new_shares` (millions), `issue_price`, `equity_price`, `purchase_price`, `uplift`, `uplift_deferred_tax`, `net_assets_acquired`, `goodwill`, `goodwill_debt_at_fair_value`, `ev_paid`, `ev_paid_closing`.

`ProForma`: a closing balance sheet with the columns Rogers, Shaw, Adjustments and Closing, using the balance ids with the prefix `closing_`; then, by year from 2022E, the income, balance and cash flow ids above plus `synergies`, `integration`, `uplift_amortization`, `debt_rogers`, `debt_shaw`, `debt_deal`, `leverage`. `leverage_closing` is a single value, and so is `leverage_2020`: both companies' FY2020 net debt (Shaw's with the buybacks, without preferred shares) plus `new_debt`, on their FY2020 EBITDA, less the same derivative assets. `payout` = dividends over net income, by year. Here `ebitda` includes synergies, and `depreciation` leaves out `uplift_amortization`.

`Accretion`, 2022E to 2027E: `eps_alone`, `eps_merged`, `accretion` (merged over alone, less 1), `eps_cash_merged`, `accretion_cash`, `eps_no_synergies`, `accretion_no_synergies`.

`Returns`: single values `value_savings`, `value_integration`, `value_synergies`, `shaw_value`, `net_value`, `synergies_needed` (the yearly run-rate at which `net_value` is 0), `net_value_multiple`, `synergies_needed_multiple`, `extra_investment_cost`; by year from 2022E `nopat`, `invested_capital`, `return_on_deal`, `cost_of_capital`.

`Scenarios`: one row per scenario, number in A, name in B, then columns headed `accretion_2022E`, `accretion_2023E`, `accretion_2024E`, `leverage_closing`, `leverage_2024E`, `net_value`, `net_value_multiple`, `return_2024E`, `cost_of_capital`, `largest_balance_error`.

`Checks`: columns id, description, value, tolerance, pass. The last row is `all_checks`, with 1 when every check passes.

# The receipt

`model/final/deal_receipt.xlsx` is the frozen workbook plus four sheets. Every formula and input on the 13 frozen sheets is the same as at the tag `announcement-day`; a test compares them. Built by `scripts/build_receipt.py`, which reuses `scripts/build_model.py`. `scripts/add_macro.py` then makes `model/final/deal_receipt.xlsm`. The rules for judging are in `docs/RECEIPT_PLAN.md`.

`Results`: every figure used from `data/facts_later.csv`, with id, value, unit, document, page and link, in the style of `Inputs`. When two reports print the same figure, the id gets the document after it, as in `TELUS.revenue.FY2023.T_AR24`; use that form for every later fact. The other three sheets have no typed numbers. Same layout rules: row ids in A, labels in B, units in C, headers in row 4.

Chosen reports: Rogers 2022 and 2023 from RCI_AR23, 2024 from RCI_AR24, 2025 from RCI_AR25; Shaw FY2022 from SHAW_AR22; peers' 2022 to 2023 step from their 2023 report and 2023 to 2024 step from their 2024 report. Facts `Rogers.adjusted_ebitda.*` come from the statement `segment_later`.

`Peers`, columns headed `BCE`, `TELUS`, `Average`: `cost_growth`, `ebitda_growth` (both 2022 to 2024, the two yearly steps multiplied), `margin_change` (the two yearly changes added). TELUS costs are revenue less adjusted EBITDA; BCE costs are printed. The average is the mean of the two results.

`Forecast`, columns headed `forecast`, `without_wireless`, `actual`, `difference`, `difference_share`. Forecast is `ProForma` 2024E, live scenario. `without_wireless` takes out Shaw's wireless segment as forecast on the sheet `Shaw`; its capital spending and depreciation are Shaw's shares of revenue times wireless revenue. `difference` is actual less `without_wireless`, or less `forecast` in rows where wireless can't be taken out.
- With wireless out: `revenue`, `operating_costs` (positive, revenue less adjusted EBITDA), `ebitda`, `margin`, `capex` (positive), `depreciation` (positive, with uplift amortization in the forecast).
- As forecast: `finance_costs` (positive), `net_income`, `eps`, `leverage`, `payout_net_income`, `payout_free_cash_flow`, `return_on_capital`, and `goodwill` (`Deal` against the purchase note at April 3, 2023; blank under `without_wireless`).
- `return_on_capital` = (adjusted EBITDA - depreciation) x (1 - tax rate) / (equity + borrowings + leases - cash, restricted cash included), year end, at the model's tax rate for forecast and actual alike.
- A second table by year, headers `FY2022` to `FY2025` in its own header row: `actual_revenue`, `actual_ebitda`, `actual_margin`, `actual_eps`, `actual_eps_adjusted`, `actual_cash_flow_per_share`, `actual_leverage`, `actual_return_on_capital`, `actual_borrowing_rate`. 2023 is marked as a part year with Shaw, 2025 as including MLSE from July.

`Receipt`, the first sheet in the file:
- The promises, one row each, columns `promised`, `got`, `verdict`, `source`: `synergies`, `eps_reported`, `eps_adjusted`, `cash_flow_per_share`, `leverage`, `payout`, `rating`, `closing`. Verdict words are exactly those in the plan. Verdicts are formulas on the figures. `synergies` can only be "company says met, filings can't confirm" or "not met", since no filing shows it. For earnings and cash flow per share, `got` is the change from 2022 to 2024 and "met" means a rise. `payout` is met only if both ratios are below 30%.
- Did the saving show up? Columns headed `BCE`, `TELUS`, `Average`, `No peers`: `combined_costs_2022` (Rogers plus Shaw wireline), `cost_test`, `margin_test` (blank under `No peers`), and `saving_verdict`: "visible in the accounts", "partly visible" or "not visible", from the averages, by the plan's rule.
- Was the price earned back? Same columns without `No peers`: `rogers_alone_ebitda`, `extra_ebitda`, `shaw_depreciation`, `extra_profit` (after tax), `price`, `deal_return`. Next to it the 5.0% to 6.0% cost of capital, the model's 2024E `return_on_deal` and Rogers' 2024 average borrowing rate. `price` = `net_cash_paid` + `share_consideration` + Shaw's borrowings and leases taken on + `shaw_costs` for 2022 to 2024. Its parts are rows too. Bank advances and the Freedom Mobile proceeds are already in `net_cash_paid`.
- Added later, not used for a verdict: `cable_cost_test` and `cable_margin_test` (Rogers' cable plus Shaw wireline in 2022, against cable in 2024, same peers), `margin_test_outage` ($150 million added to 2022 revenue and adjusted EBITDA), `deal_return_2025`. For that one: 2025 adjusted EBITDA less Media's change from 2024 (both from RCI_AR25), "Rogers alone" held at its 2024 level, and `shaw_costs` for 2025 added to the price.
- What this can't show, in plain words, from section 6 of the plan. "Not investment advice. Not connected to Rogers or Shaw."

`Checks` stays frozen. New checks go at the foot of `Receipt`, ending in `receipt_checks`: every table's average equals the mean of its parts; the price's parts add up to the purchase note (consideration plus borrowings and leases, plus bank advances, less Freedom proceeds, plus costs); actual adjusted EBITDA equals revenue less operating costs; the live scenario is 1.

Added after the checker's first pass, December 28, 2026. Where these differ from the lines above, these win:
- **Forecast `payout_free_cash_flow`**: free cash flow the way Rogers prints it, since the actual ratio is Rogers' own: merged adjusted EBITDA, less capital spending, less interest on borrowings net of interest on cash (lease interest left out), less cash tax (tax in the income statement plus the tax effect of `uplift_amortization`).
- **`eps_reported` and `eps_adjusted`** get one more column, `rogers_alone`: the frozen forecast `eps_alone` for 2024E. `got` stays the change since 2022. "met" needs both: above 2022, and above `rogers_alone`. This is the plan's own test, which the first version of this section had shortened.
- **`leverage`** is met below 5.5, since the release says "just over 5". **`synergies`** needs at least 1,000. The verdict on `payout` uses the higher of the two ratios; its `got` cell is text and isn't compared.
- **More row ids** in the price table of `Receipt`, value in the first column when there is no split by peer: `shaw_borrowings`, `shaw_leases`, `cost_of_capital_low`, `cost_of_capital_high`, `model_return_on_deal` (2024E), `borrowing_rate_2024`. Costs, prices and `shaw_depreciation` are positive numbers here.
- **One more view, not used for a verdict**: `deal_return_new_depreciation`, the 2024 return with Shaw's property at its value on the closing date. Depreciation is the 1,053 printed for April 3 to December 31, 2023 (`Shaw.purchase.depreciation_since_closing_2023`), times 12/9, in place of `shaw_depreciation`. It stands directly under `deal_return`, because it is the less flattering figure.
- **Notes on the sheet**, in plain words: the forecast assumed an earlier closing, so its 2024 has had more time to save costs than the real 2024, which was months 10 to 21; finance costs, net income, earnings per share, leverage, payout and return in `Forecast` still include the wireless business Shaw had to sell; `deal_return_2025` holds "Rogers alone" at its 2024 level, which flatters it.
- When wireless comes out of the forecast, the eliminations between Shaw's segments stay in, and wireless capital spending and depreciation use wireless revenue before eliminations.

Added after the finished workbook was compared, December 28, 2026. These win over the lines above:
- **`deal_return_full_depreciation`** stands directly under `deal_return`: the 2024 return after `shaw_depreciation` plus the depreciation and amortization Rogers recorded for 2024 on the extra value it gave Shaw's assets (`Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24`, 917). It charges everything the accounts charge for what was bought. `deal_return_new_depreciation` covers property only and moves to the added-later views. The sheet's top line shows `deal_return` and `deal_return_full_depreciation`.
- **`eps_adjusted_with_depreciation`**, a row under `eps_adjusted`, not used for a verdict: 2024 adjusted earnings per share with that 917 put back, after tax at the model's rate, over 2024's basic weighted shares. Columns: `promised` as for `eps_adjusted`, `got` the change from 2022's adjusted figure, `rogers_alone`, and the figure itself under `figure_2024`. Its `verdict` cell says "added later, not a verdict".
- `closing`: `promised` and `got` are text ("by June 2022", "April 3, 2023"). `saving_verdict` is under `Average`; the same words under `BCE` and `TELUS` show each peer alone.
- `Results` lists every later figure the workbook uses. Each row must match the CSV.

Added after the blind review of the final sheets, December 28, 2026. These win over the lines above:
- **`shaw_costs`** covers 2021 to 2024. 2021 is `Rogers.shaw_costs.FY2021.RCI_AR22` (137). The plan says "costs reported to date", and the first version left 2021 out. The price is 24,185.
- **Two more rows directly under `deal_return_full_depreciation`**, added later, not used for a verdict: `deal_return_outage` (`deal_return` with the 150 of outage credits added to Rogers' 2022 adjusted EBITDA before it grows at the peers' rate) and `deal_return_consent_fees` (`deal_return` with `Rogers.consent_fees.FY2023.RCI_AR23`, 819, added to the price).
- **`return_against_capital`** and, new, **`full_return_against_capital`** (for `deal_return_full_depreciation`) say "above", "inside the range" or "below" for each peer and the average.
- **`cash_flow_per_share`** gets `rogers_alone` too: operating cash flow over shares for 2024E in the frozen model. "met" needs both, as for earnings.
- **Verdict words.** `eps_adjusted`: "met, on Rogers' own measure only" or "not met". `eps_adjusted_with_depreciation`: "would be met (added later)" or "would not be met (added later)", by the same two tests as `eps_adjusted`.
- **Headers.** Row 4 keeps the row and column ids and is hidden. The row above it says the same in plain words, such as "2024 figure" and "Our forecast without Shaw".
- **Checks** must also catch a typed-over formula or a mistyped input: every cell on `Receipt`, `Forecast` and `Peers` that should hold a formula does (`ISFORMULA`); the figures on `Results` add up to a control total stored there when the file was built; BCE's revenue less costs equals its adjusted EBITDA in every year used.
