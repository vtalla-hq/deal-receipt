# Progress

Read `~/portfolio/MASTER2.md` (Project E) first. This file says where the work stands.

## Rules learned
- `about.rogers.com/robots.txt` asks for 600 s between automated requests. `scripts/download.py` waits. Don't fetch from that host by other means.
- SEC systems: not used (no approved contact). GlobeNewswire, newswire.ca and corpo.cogeco.com refuse automated access: not used.
- Order that must hold: announcement facts, workbook, review, commit and tag `announcement-day`, then later results.
- Rogers documents marked `later` in `data/sources.csv` download in the background into `raw/`. Nobody opens them before the tag.

- Excel's "trust access to the VBA project" setting is off and stays off. `ms-ovba` (PyPI, 0.0.1) builds `vbaProject.bin` from the `.bas` file; tested in real Excel: the macro ran and recalculated a cell. On Windows its zero date must be patched to 1970.
- Power BI Desktop isn't installed. Deliver the data model, DAX and build steps, and say there is no `.pbix`.

## Done
- E1 for the announcement: 469 facts, each found on its page (`scripts/verify_facts.py`), 66 printed totals reconciled in SQL (`scripts/build_db.py`).
- E2 workbook built (Opus agent A) and E4 checker built (Opus agent B), apart from each other. `uv run python checker/compare.py`: 1,112 cells, 0 misses, first real comparison (after one header-matching fix in the checker).
- `docs/RECEIPT_PLAN.md`: how the deal will be judged, committed before any later figure was loaded.

- Macro: `vba/Scenarios.bas`, packed and run in real Excel by `scripts/add_macro.py`. The final `.xlsm` is made after the last workbook change.
- E2 blind review, round 1 (new Opus agent, sources and finished file only): its rebuild matched to 2e-11 and all 469 facts were right. It found 14 method, control and wording problems. The ones accepted are in `docs/CONTRACT.md` (commit 8730eaa): value at closing, spending equal to depreciation in the last year, buybacks after August 2020, the growth lever carried past 2027, new checks, and the company's claims next to ours on the cover.
- Peer reports (TELUS and BCE, 2023 to 2025) downloaded, not opened.

## In progress
- Agent A updates the workbook to the amended contract. Agent B updates the checker after that, from the contract alone.
- Neon agent checks the facts against the pages (second check).
- `scripts/download.py` in the background for the later Rogers reports. No later report is opened before the tag.

## Next
- Compare, fresh re-check by a new agent, tag `announcement-day`. Then later results, final workbook, deck, memo, Power BI files, site, P1.
