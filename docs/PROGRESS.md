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

## In progress
- E2 review by a new Opus agent, from the sources and the finished file only.
- Neon agent checks all 469 facts against the pages.
- `scripts/download.py` in the background for the later Rogers reports. Not to be opened before the tag.

## Known issue to fix in the same batch as the review
- Terminal value: in 2027 depreciation is above capital spending plus new leases, which overstates the tax shield forever.

## Next
- Fix findings in both the workbook (agent A) and the checker (agent B), fresh re-check, tag `announcement-day`. Then later results, final workbook with `vba/`, deck, memo, Power BI files, site, P1.
