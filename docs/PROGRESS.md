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
- Repo, CI, SQL layer, fact checker, Shaw and deal facts, prior art, `docs/CONTRACT.md` (model rules), Shaw and deal assumptions, scenarios.

## In progress
- `scripts/download.py` in the background, Rogers 2020 annual report first.

## Next
- Rogers FY2020 and FY2019 facts and assumptions, then the workbook (E2, own agent), review (new agent) and checker (E4, another agent), then tag `announcement-day`.
