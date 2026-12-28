# Results log

Machine for all entries: Windows 11, Excel 16.0 (build 20625), Python 3.12 or later through uv. Date: 2026-12-28.
Amounts are CAD millions unless marked. A cell is given as sheet, row id, column header; row ids are in column A.

## The receipt

Commands: `uv run python scripts/build_receipt.py`, then `uv run python scripts/excel.py model/final/deal_receipt.xlsx`

| Result | BCE | TELUS | Average | Cell |
|---|---|---|---|---|
| Cost test, 2024 | 82 | 1,242 | 662 | `Receipt` `cost_test` |
| Margin test, 2024 | 502 | 531 | 517 | `Receipt` `margin_test` |
| Return on the price, 2024 | 6.3% | 4.2% | 5.2% | `Receipt` `deal_return` |
| The same, after all depreciation on what was bought (added later) | 3.5% | 1.4% | 2.4% | `Receipt` `deal_return_full_depreciation` |
| Return without the 2022 outage credits (added later) | 5.8% | 3.7% | 4.7% | `Receipt` `deal_return_outage` |
| Return with 819 of consent fees in the price (added later) | 6.1% | 4.1% | 5.1% | `Receipt` `deal_return_consent_fees` |
| Cost test, cable business alone (added later) | 755 | 1,187 | 971 | `Receipt` `cable_cost_test` |
| Margin test without the 2022 outage credits (added later) | 413 | 442 | 428 | `Receipt` `margin_test_outage` |

| Result | Value | Cell |
|---|---|---|
| Cost test with costs held at 2022, no peer | 137 | `Receipt` `cost_test` `No peers` |
| Verdict on the savings | partly visible | `Receipt` `saving_verdict` `Average` |
| Price | 24,185 | `Receipt` `price` |
| Adjusted earnings per share with the 917 put back | $3.82 | `Receipt` `eps_adjusted_with_depreciation` `figure_2024` |
| Rogers alone in 2024, our forecast | $4.67 a share | `Receipt` `eps_adjusted` `rogers_alone` |

## Forecast against 2024

| Line | Forecast without wireless | Actual | Cell |
|---|---|---|---|
| Revenue | 20,195 | 20,604 | `Forecast` `revenue` |
| Adjusted EBITDA | 9,766 | 9,617 | `Forecast` `ebitda` |
| Margin | 48.4% | 46.7% | `Forecast` `margin` |

| Line, wireless included in the forecast | Forecast | Actual | Cell |
|---|---|---|---|
| Finance costs | 1,538 | 2,295 | `Forecast` `finance_costs` |
| Net income | 3,222 | 1,734 | `Forecast` `net_income` |
| Net debt over adjusted EBITDA | 3.6 | 4.5 | `Forecast` `leverage` |
| Earnings per share, as reported | $6.09 | $3.25 | `Forecast` `eps` |
| Return on invested capital | 8.0% | 6.5% | `Forecast` `return_on_capital` |

## Announcement-day model

Built in December 2026 from documents published by March 15, 2021, plus the bank opinions in Shaw's April 2021 circular. Frozen at the tag `announcement-day`, commit `00760cf`. The same cells are in both workbooks.

| Result | Value | Cell |
|---|---|---|
| Shaw per share, growth method and multiple method, against the $40.50 offer | $33.34 and $36.12 | `DCF` `value_per_share`, `value_per_share_multiple` |
| Net value to Rogers with the full savings | 8,815 and 10,207 | `Returns` `net_value`, `net_value_multiple` |
| Savings needed to break even, per year | 338 and 233 | `Returns` `synergies_needed`, `synergies_needed_multiple` |
| Change in 2024 earnings per share from the deal | +30.6% | `Accretion` `accretion` `2024E` |
| The same without savings | +0.7% | `Accretion` `accretion_no_synergies` `2024E` |
| Goodwill | 11,927 | `Deal` `goodwill` |

## Checks

| Check | Command | Result |
|---|---|---|
| Python against Excel, final workbook | `uv run python checker/compare.py model/final/deal_receipt.xlsx` | 1,599 cells, 0 misses. Tolerance 0.001 on amounts, 0.000001 on ratios. Largest difference shows as 0.000000000 |
| Python against Excel, frozen workbook | `uv run python checker/compare.py` | 1,243 cells, 0 misses |
| Facts found on their pages (needs the reports) | `uv run python scripts/verify_facts.py` | 1,141 facts on 95 pages, 0 not found |
| Printed totals add up | `uv run python scripts/build_db.py` | 173 totals, 0 that don't add up |
| Power BI measures in Excel's Data Model | `uv run python scripts/build_powerbi.py` | 23 values, 0 wrong. With two measures broken on purpose, 7 wrong |
