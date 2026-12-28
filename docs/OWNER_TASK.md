# Walkthrough: from an annual report to a verdict

Claude Code agents wrote this. This page is for the owner, to be able to explain it. It follows one answer, the cost test with BCE,
through every part of the project. To follow along, open `model/final/deal_receipt.xlsx`. Row ids are in column A, which is folded
away on `Receipt`: click the small plus sign above the columns.

## 1. A figure from a report

`data/facts_later.csv` has one row per printed figure. Rogers' 2024 operating costs are 10,987, with the document and page they
came from. `scripts/verify_facts.py` opens that page and looks for the figure. `sql/schema.sql` then checks that lines add up to
their printed totals, and lists figures that a later report printed differently. Nothing is overwritten.

## 2. The question

If Rogers and Shaw had stayed apart and their costs had moved like BCE's, what would they have spent in 2024? Compare with what
Rogers did spend.

## 3. By hand

1. Costs in 2022: Rogers 9,003 plus Shaw's cable business 2,121 is **11,124**.
2. BCE's telecom costs fell 0.5% from 2022 to 2024 (`Peers`, `cost_growth`).
3. So the two would have spent about **11,069** in 2024.
4. Rogers spent **10,987**. The gap is **82**.
5. With TELUS, whose costs grew 9.9%, step 3 gives 12,229 and the gap is **1,242**.
6. The average is **662**. The rule, written beforehand, says "visible" at 1,000 or more in both tests, and "partly visible" above 0.

## 4. In the workbook

`Receipt`, rows `combined_costs_2022` to `cost_test`. Every cell is a formula. `Results` holds the later figures with links to the
reports, and the 13 sheets after that are the 2021 model, unchanged.

## 5. The second opinion

`checker/receipt.py`, function `cost_test`, does the same sum from the CSV files. Its author never saw the workbook's formulas.
`checker/compare.py` compares the two, cell by cell.

## 6. Try to break it

Change a figure in a copy: on `Results`, make Rogers' 2024 operating costs 11,987. `receipt_checks` at the foot of `Receipt` turns to
0, because revenue less costs no longer gives adjusted EBITDA. Then run `compare.py` on the copy and read the list of misses.

## What's left for you

The Power BI report page. [powerbi/BUILD.md](../powerbi/BUILD.md) has the steps.
