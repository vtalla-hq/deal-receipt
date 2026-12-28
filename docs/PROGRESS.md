# Progress

Read `~/portfolio/MASTER2.md` (Project E) first. This file says where the work stands.

## Rules learned
- `about.rogers.com/robots.txt` asks for 600 s between automated requests. `scripts/download.py` waits. Don't fetch from that host by other means.
- SEC systems: not used (no approved contact). GlobeNewswire, newswire.ca and corpo.cogeco.com refuse automated access: not used.
- Order that must hold: announcement facts, workbook, review, commit and tag `announcement-day`, then later results.
- Rogers documents marked `later` in `data/sources.csv` download in the background into `raw/`. Nobody opens them before the tag.

## Done
- Repo base, `scripts/download.py`, `scripts/verify_facts.py`, Shaw and deal facts (`data/facts_announcement.csv`).

## In progress
- Prior art (Neon agent), Rogers 2020 annual report download.

## Next
- Rogers FY2020 and FY2019 facts, `docs/CONTRACT.md`, SQL, E2 workbook.
