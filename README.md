# Deal Receipt

Did Rogers' purchase of Shaw deliver what the company promised, and did shareholders get their money's worth?

**Partly, and not clearly.** Rogers promised more than $1 billion a year of savings and reported $1 billion, but no filing lets us check it. Compared with
two rivals, our tests on its 2024 accounts point to between $0.1 and $1.2 billion: on average $0.7 billion on costs and $0.5 billion on margin. We estimate the deal earned 5.2% on its price in
2024 (4.2% to 6.3%, depending on the rival). That is near the low end of the 5% to 6% cost of capital that Shaw's bank CIBC estimated in
2021. After all the depreciation Rogers books on what it bought, it earned 2.4% (1.4% to 3.5%).

**See it:** https://deal-receipt.vercel.app

## Results

All money is in Canadian dollars. BCE and TELUS stand in for "no merger", so most answers are a range.

| Question | With BCE | With TELUS | Average |
|---|---|---|---|
| What the cost test points to in 2024 (Rogers reported $1,000 million) | $82 million | $1,242 million | $662 million |
| What the margin test points to in 2024 | $502 million | $531 million | $517 million |
| 2024 return on the $24.2 billion price, our main measure | 6.3% | 4.2% | 5.2% |
| The same, after all depreciation on what was bought (added later) | 3.5% | 1.4% | 2.4% |
| The main measure, without the July 2022 outage credits (added later) | 5.8% | 3.7% | 4.7% |

| Promise in March 2021 | What happened | Verdict |
|---|---|---|
| Savings above $1 billion a year within two years | Rogers reported $1 billion a year by early 2024. The promise was more than that | company says met, filings can't confirm |
| Much higher earnings per share from the first year, as reported | $3.33 in 2022, $1.62 in 2023 when it closed, $3.25 in 2024 | not met |
| The same, as Rogers adjusts it | $3.79 to $5.09. With the $917 million of depreciation it leaves out: $3.82, which wouldn't pass | met, on Rogers' own measure only |
| Much higher cash flow per share from the first year | $8.90 to $10.64. Rogers gave no number, so met means above both 2022 and our forecast for Rogers alone | met |
| Debt just over 5 times yearly operating profit before depreciation, at closing | 5.1 with a full year of Shaw. Rogers also printed 6.2, counting three months of it, which wouldn't pass | met |
| Dividends below 30% within 24 months | 35.2% of free cash flow, 61.8% of net income. Rogers didn't say 30% of what, so we needed both below it. Cash dividends alone were 24% of free cash flow | not met |
| Investment-grade credit rating kept | Yes, at four agencies | met |
| Closing in the first half of 2022 | April 3, 2023 | not met |

The main results, with workbook cell, command, machine and date: [docs/RESULTS.md](docs/RESULTS.md).

## What's here

| File | What it is |
|---|---|
| [deal_receipt.xlsx](model/final/deal_receipt.xlsx) | The model: three statements for both companies, a DCF of Shaw, comparable deals, purchase price allocation, accretion, sensitivity, and the receipt. The `.xlsm` beside it adds one macro that runs seven scenarios |
| [deal_receipt_2021.xlsx](model/announcement/deal_receipt_2021.xlsx) | The same model as it stood before later results were loaded |
| [Deck](deck/deal_receipt.pptx) and [memo](deck/memo.docx) | Ten slides for a deal committee, and two pages for someone who isn't in finance |
| [checker/](checker) | A Python program that works everything out again and compares it with the workbook |
| [data/](data) | 1,141 figures from annual reports, each with document, page, period and unit |
| [powerbi/](powerbi) | Tables, tested measures and build steps. There's no `.pbix` file yet |

## How it works

```
filings --> facts with pages --> SQL checks printed totals --> Excel model --> frozen in git
                                                                                    |
later reports --> facts with pages --> forecast against actual, two peers --> receipt
                                                                                    |
                                          separate Python program recomputes every sheet
```

1. The 2021 model uses only documents published by announcement day, plus the bank opinions in Shaw's shareholder circular that April.
   We built it in December 2026. It was committed and tagged `announcement-day`, together with the
   [rules for judging](docs/RECEIPT_PLAN.md), before any later figure was loaded. Changes made to the rules afterwards are listed there.
2. The 2024 results are compared with that forecast, and with how costs and margins moved at BCE and TELUS.
3. Python and Excel agree on all 1,599 cells compared, to within 0.001 on amounts and 0.000001 on ratios.

## Run it

Needs [uv](https://docs.astral.sh/uv/). This runs the tests on any system:

```
uv run pytest
```

To compare the workbook with the Python program: `uv run python checker/compare.py model/final/deal_receipt.xlsx`. To rebuild the
workbook you need Excel on Windows: `uv run python scripts/build_receipt.py`, then `uv run python scripts/excel.py model/final/deal_receipt.xlsx`.
The annual reports aren't in git. `uv run python scripts/download.py` fetches them and checks each against its checksum. It waits
ten minutes between files from Rogers, as that site asks.

## Limits

- **One deal, two peers, no experiment.** The cost test runs from $82 million to $1,242 million depending on the peer. TELUS bought
  LifeWorks in September 2022, which lifts its cost growth.
- We can't say what would have happened without the merger, what Rogers counted as a saving, or whether customers paid for it.
- **The rules weren't written blind.** We already knew that the deal closed, that Rogers reported $1 billion, a few later debt
  figures, and some 2022 and 2023 results for BCE and TELUS.
  The [plan](docs/RECEIPT_PLAN.md) lists what was known.
- **The main measure sits on the edge.** 5.2% is just inside the range. Without the 2022 outage credits it is 4.7%, just below.
- The lower return, 2.4%, was added after the results were known. So were the $3.82 and the outage view. None is used for a verdict, but
  all three are worse: 2.4% and 4.7% fall below the 5% to 6% range, and $3.82 is below the $4.67 we forecast for Rogers alone.
- The price leaves out $819 million of fees Rogers paid to keep the Shaw financing when closing slipped. With them the return is 5.1% (4.1% to 6.1%, added later).
- 2022 isn't a clean starting point. Interest on money borrowed early for Shaw had already cut its earnings by about $0.31 a share.
- Rogers' after-tax return on all its capital was 8.4% in 2022, 6.0% in 2023, 6.5% in 2024 and 5.5% in 2025. The deal isn't the only
  reason it moved: Rogers took in MLSE, a sports company, in 2025.
- Net income in 2024 was 46% below the forecast and finance costs 49% above it. Those two forecasts still include Shaw's wireless business.
  Debt was 4.5 times adjusted EBITDA, against 3.6 in the forecast, which also includes wireless.
- Four choices the rules had left open were made after the reports were opened. They are in the plan. One matters: the debt promise is met
  because we used Rogers' 5.1, not its 6.2, with a limit of 5.5.
- Shaw's wireless business wasn't all sold. About 501,000 Shaw Mobile customers stayed with Rogers, and we can't separate their costs.
- Shaw's 2022 depreciation for its cable business isn't printed. We split its total by revenue.
- The forecast assumed the deal would close at the start of 2022. It closed 15 months later, so the forecast's 2024 had more time to save.
- About 75% of the Shaw valuation comes from the years after 2027, as is usual for this method.

Not investment advice. Not connected to Rogers or Shaw.

## How this was made

Claude Code agents did most of the work: the facts, the model, the checker, the page and these documents. The owner chose the question
and directed them. The checker was written by a different agent from the workbook, from the written rules alone. Agents that hadn't seen
the work rebuilt the results, broke the workbook on purpose, and found mistakes that were then fixed, such as a year of deal costs missing
from the price.

## More

[Questions and answers about the model](docs/DEFEND.md) · [walkthrough](docs/OWNER_TASK.md) · [model rules](docs/CONTRACT.md) ·
[prior art](docs/PRIOR_ART.md) · [progress log](docs/PROGRESS.md)

Built with Excel, VBA, PowerPoint, SQL (DuckDB) and Python.
