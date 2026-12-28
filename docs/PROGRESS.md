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
- E1 for the announcement: 467 facts, each found on its page (`scripts/verify_facts.py`), printed totals reconciled in SQL (`scripts/build_db.py`).
- Prior art, `docs/CONTRACT.md`, assumptions, scenarios.

## In progress
- E2 workbook: Opus agent, owns `scripts/build_model.py`, `scripts/excel.py`, `model/`, `tests/test_model.py`.
- E4 checker: a different Opus agent, owns `checker/`, `tests/test_checker.py`. Works from the contract and the CSVs, not from E2's code.
- `scripts/download.py` in the background for the later Rogers reports. Not to be opened yet.

## Next
- Compare the two, E2 review by a new agent, fix, tag `announcement-day`. Then later results.
