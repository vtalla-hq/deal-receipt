# Deal Receipt

Did Rogers' purchase of Shaw deliver what the company promised, and did shareholders get their money's worth?

**Partly, and not clearly.** Rogers reported the $1 billion a year of savings it promised. Its 2024 accounts show part of that.
The deal earned 5.3% on its price in 2024 on our planned measure, or 2.5% after all the depreciation Rogers books on what it
bought. The money cost 5% to 6%.

**See it:** https://deal-receipt.vercel.app

## Results

All money is in Canadian dollars. BCE and TELUS stand in for "no merger", so most answers are a range.

| Question | With BCE | With TELUS | Average |
|---|---|---|---|
| Savings that show up in 2024 costs ($1,000 million promised) | $82 million | $1,242 million | $662 million |
| Savings that show up in the 2024 profit margin | $502 million | $531 million | $517 million |
| 2024 return on the $24.0 billion price, as planned | 6.3% | 4.2% | 5.3% |
| The same, after all depreciation on what was bought (added later) | 3.5% | 1.4% | 2.5% |

| Promise in March 2021 | What happened | Verdict |
|---|---|---|
| Savings above $1 billion a year within two years | Rogers reported $1 billion a year by early 2024 | company says met, filings can't confirm |
| Much higher earnings per share, as reported | $3.33 in 2022, $3.25 in 2024 | not met |
| The same, as Rogers adjusts it | $3.79 to $5.09. With the $917 million of depreciation it leaves out: $3.82 | met, by the rule set beforehand |
| Much higher cash flow per share | $8.90 to $10.64 | met |
| Debt just over 5 times yearly earnings at closing | 5.1 with a full year of Shaw, 6.2 as reported | met |
| Dividends below 30% within 24 months | 35.2% of free cash flow, 61.8% of net income | not met |
| Investment-grade credit rating kept | Yes, at four agencies | met |
| Closing in the first half of 2022 | April 3, 2023 | not met |

Every number, with its workbook cell, command, machine and date: [docs/RESULTS.md](docs/RESULTS.md).

## What's here

| File | What it is |
|---|---|
| [deal_receipt.xlsx](model/final/deal_receipt.xlsx) | The model: three statements for both companies, a DCF of Shaw, comparable deals, purchase price allocation, accretion, sensitivity, and the receipt. The `.xlsm` beside it adds one macro that runs seven scenarios |
| [deal_receipt_2021.xlsx](model/announcement/deal_receipt_2021.xlsx) | The same model as it stood before later results were loaded |
| [Deck](deck/deal_receipt.pptx) and [memo](deck/memo.docx) | Ten slides for a deal committee, and two pages for someone who isn't in finance |
| [checker/](checker) | A Python program that works everything out again and compares it with the workbook |
| [data/](data) | 1,135 figures from annual reports, each with document, page, period and unit |
| [powerbi/](powerbi) | Tables, tested measures and build steps. There's no `.pbix` file yet |

## How it works

```
filings --> facts with pages --> SQL checks printed totals --> Excel model --> frozen in git
                                                                                    |
later reports --> facts with pages --> forecast against actual, two peers --> receipt
                                                                                    |
                                          separate Python program recomputes every sheet
```

1. The 2021 model uses only documents published by announcement day. It was committed and tagged `announcement-day`, together with
   the [rules for judging](docs/RECEIPT_PLAN.md), before any later figure was loaded. Changes made to the rules afterwards are listed there.
2. The 2024 results are compared with that forecast, and with how costs and margins moved at BCE and TELUS.
3. Python and Excel agree on all 1,568 cells compared, to within 0.001 on amounts and 0.000001 on ratios.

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
- **The rules weren't written blind.** We already knew that the deal closed, that Rogers reported $1 billion, and a few later debt figures.
  The [plan](docs/RECEIPT_PLAN.md) lists what was known.
- The lower return, 2.5%, was added after the results were known. So was the $3.82. Neither changes a verdict.
- Shaw's 2022 depreciation for its cable business isn't printed. We split its total by revenue.
- The forecast assumed the deal would close at the start of 2022. It closed 15 months later, so the forecast's 2024 had more time to save.
- About 75% of the Shaw valuation comes from the years after 2027, as is usual for this method.

Not investment advice. Not connected to Rogers or Shaw.

## How this was made

Claude Code agents did most of the work: the facts, the model, the checker, the page and these documents. The owner chose the question
and directed them. The checker was written by a different agent from the workbook, from the written rules alone. Agents that hadn't seen
the work reviewed the workbook, broke it on purpose and rebuilt its results.

## More

[Questions and answers about the model](docs/DEFEND.md) · [walkthrough](docs/OWNER_TASK.md) · [model rules](docs/CONTRACT.md) ·
[prior art](docs/PRIOR_ART.md) · [progress log](docs/PROGRESS.md)

Built with Excel, VBA, PowerPoint, SQL (DuckDB) and Python.
