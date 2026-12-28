# Defend it: questions about this model

For the owner. Practise aloud with `model/final/deal_receipt.xlsx` open. Amounts are CAD millions. Cells are given as sheet and row id.

## The answer

**1. What did you find, in one sentence?**
Rogers promised more than $1 billion a year of savings and reported $1 billion, our tests on the 2024 accounts find part of that on average, and the price hasn't clearly been
earned back: we estimate 5.2% on our main measure (4.2% to 6.3%, depending on the rival), or 2.4% (1.4% to 3.5%) after all the
depreciation on what it bought, against the 5% to 6% cost of capital that Shaw's bank CIBC estimated in 2021.
`Receipt`

**2. Which number should I trust, 5.2% or 2.4%?**
They answer different questions. The first charges Shaw's own old depreciation, 915. The second adds the 917 Rogers recorded in 2024
on the extra value it gave Shaw's assets when it bought them. If you ask what the buyer earned on what it paid, the second is stricter
and I'd lead with both. The first was in the plan. The second was added after I saw the results, and says so.
The first also sits on the edge: add back the July 2022 outage credits and it drops to 4.7% (3.7% to 5.8%), below the range.
`Receipt` `deal_return`, `deal_return_full_depreciation`

**3. So was it a bad deal?**
I can't say that. One year is early, two peers are a weak comparison, and nobody can see Rogers without the merger. I can say the
accounts don't yet show a return clearly above the cost of the money.

## Accounting

**4. Walk me through $10 of extra depreciation.**
At the model's 26.3% tax rate:
- **Income statement:** pretax income falls 10, tax falls 2.63, net income falls **7.37**.
- **Cash flow:** start with net income, down 7.37. Add back the 10, because no cash left. Cash rises **2.63**, the tax saved. This assumes
  the tax office allows the same depreciation. If it doesn't, cash doesn't move and deferred tax does instead.
- **Balance sheet:** cash up 2.63, fixed assets down 10, so assets fall 7.37. Equity falls 7.37. It balances.

**5. Where did the goodwill come from?**
Rogers paid 20,298 for Shaw's shares and options. Shaw's net assets, after removing its old goodwill, adding 4,039 for customer
relationships and the deferred tax on them, came to 8,370. The rest, **11,927**, is goodwill. The real figure was 12,186.
`Deal` `purchase_price`, `net_assets_acquired`, `goodwill`

**6. Why is there deferred tax on the extra value?**
The books now show an asset worth 4,039 more, but the tax office still sees the old value. The later depreciation won't cut taxes, so
the difference, 4,039 times 26.3%, is a liability of 1,062 from day one. `Deal` `uplift_deferred_tax`

## The deal

**7. Why was the deal accretive, or dilutive?**
Both. In our forecast, earnings per share fall 12.6% in the first year, because the bill for combining the companies comes before most
of the savings. By 2024 they're 30.6% higher. Take the savings out and 2024 is up 0.7%: Shaw's profit about covers the interest on
19,423 of new debt. Nearly all the gain is the promised savings. `Accretion` `accretion`, `accretion_no_synergies`

**8. Does accretive mean good?**
No. Borrowing at 3.1% to buy a business can lift earnings per share even if the business earns less than the cost of capital. That's why
the model has a separate net value: 8,815 with the savings and -3,791 without, on the growth method.
`Returns` `net_value`, `Scenarios`

**9. How much saving did Rogers need?**
338 a year on the growth method, 233 on the multiple method. With a cost of capital from 5% to 6% the range is 166 to 591. So at our 5.4%
the deal could pay with about a third of the promise. At 6% it needs more than half on the growth method, or about a third
on the multiple method. That is before the 6,500 Rogers promised to invest. `Returns` `synergies_needed`, `Sensitivity`

**10. What is the DCF most sensitive to?**
The cost of capital, then growth after 2027. Moving the cost of capital from 5.4% to 5.9% takes Shaw from $33.34 to $29.01 a share. Moving growth
from 1% to 1.5% takes it to $36.80. About 75% of the value lies after 2027, and those two rates drive that part.
`Sensitivity`, first table; `DCF` `terminal_share`

**11. Why is your value below the $40.50 Rogers paid?**
$33.34 is Shaw on its own. The buyer pays extra because it expects savings that Shaw couldn't make alone. Our 5.4% cost of
capital is the average of what Shaw's two banks used. `DCF` `value_per_share`

**12. Why did 2024 earnings per share come in so far below your forecast, 3.25 against 6.09?**
Finance costs were 2,295 against 1,538. Our model has the deal's debt at 3.1%; Rogers' average rate in 2024 was 4.61%. Depreciation was
higher, there were 406 of restructuring and similar costs, the deal closed 15 months later than assumed, and the forecast still includes
Shaw's wireless business, most of which had to be sold. The business itself was close: adjusted EBITDA 9,617 against 9,766. `Forecast`

## The comparison

**13. How do you know the savings are real?**
I don't. No filing has a line for them. I test whether costs and margins moved better than at two peers. The cost test gives 82 with BCE
and 1,242 with TELUS. That spread is part of the answer.

**14. Why is TELUS so different?**
Its costs grew 9.9%, partly because it bought LifeWorks in September 2022. That makes Rogers look better. The margin test is less exposed: 502
with BCE and 531 with TELUS.

**15. Why not use more peers?**
Quebecor bought Freedom Mobile, most of Shaw's wireless business, as part of this deal, so it isn't untouched. Cogeco's site doesn't allow automated downloads,
and Rogers part-owned it. Two peers are too few for a significance test, so there isn't one.

**16. Couldn't you have picked the rules to fit the answer?**
The model was built in December 2026 from documents published by March 15, 2021, plus the bank opinions in Shaw's April 2021 circular.
It and the rules were committed before the later figures were loaded, and a test checks the frozen files against that git tag.
Some facts were already known, and the plan lists them. Changes made afterwards are dated in `docs/RECEIPT_PLAN.md`. None changed a
test or a threshold, but four choices the plan had left open were filled in afterwards: a limit of 5.5 for "just over 5 times" debt, the 5.1
ratio and not the 6.2, beating both 2022 and Rogers alone for earnings, and both dividend ratios below 30%. The debt one decides a verdict:
6.2 wouldn't pass.

**17. Why is adjusted earnings per share "met, on Rogers' own measure only"?**
The rule compares Rogers' own adjusted figure with 2022 and with our forecast for Rogers alone, $4.67. $5.09 passes. Rogers leaves 917
of depreciation out of that figure. With it, $3.82 would fail the second test. So the verdict follows the rule and names whose
measure it is. 2022 is also a low starting point: Rogers was already paying interest on money it had borrowed early for Shaw.

## The checks

**18. How do you know the workbook is right?**
A separate Python program, written by a different agent from the written rules, agrees on 1,599 cells. New agents rebuilt the results without
seeing the formulas. The balance sheet balances in every period and scenario. That shows the sums are right, not that the assumptions are.

**19. Can your checks fail?**
Yes. A reviewer made 36 careless edits, and the workbook's own checks first caught 11. They were made stricter after that. Tests break the workbook on purpose, for example with a typed-over formula or the wrong year, and expect the checks to notice.
`tests/test_receipt.py`, `tests/test_checker.py`

**20. What did you do, and what did the agents do?**
Claude Code agents did most of the work. The owner chose the question and directed them. Say that plainly.
