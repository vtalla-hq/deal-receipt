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

- Second source check (Neon, all 469 facts against the pages): no wrong figure; 17 wrong labels and 7 loose reasons, fixed in commit 1607125.
- Round 1 fixes in the workbook (agent A) and checker (agent B, without seeing the workbook's code), commit 440ca4d. `uv run python checker/compare.py`: 1,234 cells, 0 misses. `uv run pytest`: 65 passed. 28 of 28 workbook checks pass in real Excel.
- Base case now: net value 9,714 (growth) or 10,207 (multiple); -2,891 without synergies; Shaw 35.13 or 36.12 a share against 40.50; 2022E/23E/24E accretion -12.6% / +10.6% / +30.6%.

- Round 2 re-check (new Opus agent, 36 deliberate breaks): rebuild matched to 2e-11. Main findings: the last year grew for free (net value about 900 too high), 19 breaks weren't caught by the Checks sheet, break-even let the integration bill shrink. All accepted; rules changed in commits 62fd125 and 2f6ccb5. Shaw's debt stays at book value, with the effect of fair value (up to 785 after tax) stated on the cover.

- Round 2 fixes, commit 721f5ff. Compare: 1,243 cells, 0 misses. Tests: 70 passed. Workbook checks: 49 of 49 in real Excel. All 19 breaks the reviewer got past the checks now fail them.
- Base case: net value 8,815 (growth) or 10,207 (multiple); -3,791 or -2,399 without synergies; break-even about 340 or 230 a year; Shaw 33.34 or 36.12 a share against 40.50; 2022E/23E/24E accretion -12.6% / +10.6% / +30.6%.
- Every source document is downloaded and matches its checksum. The later ones are unopened.

- Round 3 re-check (new Opus agent): **freeze**, no blockers. Its rebuild of the valuation matched all 7 scenarios. Corrected after it: the growth rate implied by the multiple (1.32% to 1.41%, the reviewer's own figure; nothing reads that cell) and seven sentences. No headline number changed. Compare: 1,243 cells, 0 misses.
- Known and left alone, because three rounds are the limit: working capital after 2027 grows at 2027's rate (net value about 25 too high), and the workbook's own checks don't catch every wrong input (for example fees of 10%). `checker/compare.py` does, because it reads the inputs from the CSV files.
- **Frozen:** tag `announcement-day`. `tests/test_freeze.py` checks the files against it.

- E3 figures: 655 later facts in `data/facts_later.csv` from Rogers (2022 to 2025 reports, two quarterly releases), Shaw 2022, TELUS and BCE. All found on their pages; 173 printed totals add up; 10 restated figures flagged in SQL.
- Hand calculation of the plan's tests for 2024: cost test 662 (BCE only 82, TELUS only 1,242, no peers 137); margin test 517 (502 to 531). By the plan's rule: **partly visible**. Deal return about 5.3% (4.2% to 6.3%) against 5% to 6%.

- Checker for the final sheets (`checker/receipt.py`), written apart from the workbook. First full comparison: 1,554 cells, no number that differs.
- Two less flattering views added after the results were known, and marked so: the return after all depreciation on what was bought (2.5%, against 5.3% as planned) and adjusted earnings per share with the 917 million Rogers leaves out (3.82, against 5.09).
- Power BI: tables, measures and build steps in `powerbi/`. 23 measure values tested in Excel's Data Model, 0 wrong. No `.pbix`, because Desktop isn't installed.

- Final workbook built and compared: 1,568 cells, 0 misses. `.xlsm` with the macro runs in real Excel.
- Site, second version: `site/`, 74 figures tied to workbook cells, browser checks pass at 360, 390, 768 and 1440.
- README, results log, questions and answers, and walkthrough, with a test that ties their figures to the workbook.

- Blind review of the final sheets, round 1: "publish after fixes". 123 of 125 values matched, the other two differ by rounding. All 660 later facts are on their pages. Seven things to fix: the price missed 2021's deal costs (137), the top line sounded surer than the evidence, 5.2% sits on the edge of the range, Shaw Mobile wasn't sold, and the workbook's checks missed 25 of 36 careless edits.

- Round 1 fixes are in. The checker compares 1,599 cells, 0 misses. All 36 of the reviewer's careless edits now fail a check.
- Site checked in Chrome after the fixes: no sideways scrolling at 360, 390, 768 and 1440, no console errors, no outside requests, lowest contrast 6.45 to 1, smallest text 12 px, focus visible, works with reduced motion and without JavaScript.
- P1, history scan (December 28, 2026, 41 commits, 164 stored files, Office files unpacked): no keys, no email addresses, no local paths, no report files. Every commit uses the noreply address. To repeat on the last commit.

- Blind review of the final sheets, round 2 (another new agent): "publish after fixes". 49 values recomputed, no differences; no blockers. Three phrases and some small points, all fixed. Of 21 new careless edits, 17 got past the workbook's own checks; most are in cells that `checker/compare.py` recomputes, so run both.
- Deck (10 slides) and memo (2 pages), second version, opened and rendered in PowerPoint and Word. `tests/test_deck.py` ties their figures to the workbook.
- P1, fresh clone of bfb886a (December 28, 2026): `uv sync --locked`, then 396 tests passed, none skipped; `build_db.py` 1,141 facts and 173 totals, 0 wrong; `compare.py` 1,599 cells, 0 misses; ruff clean. CI green on the same commit.
- P1, history scan of the same commit: 46 commits, 185 stored files, nothing found. Every commit uses the noreply address. No filings or long excerpts in git.

- A new reader (Opus, no earlier contact) read the site, deck, memo, README and receipt. After one look it said what the page checks and found, and what puzzled it. 287 displayed figures checked, 0 differed. Verdict "publish after fixes": two blockers, both in the wording (the 5% to 6% cost of capital comes from Shaw's April 2021 circular, not from announcement-day documents, and the site made a December 2026 forecast sound like one from 2021), 20 to fix and 9 minor. All fixed.
- Re-check of those fixes (another new agent): 320 figures checked, 1 differed by a cent ($36.81, now $36.80). 28 of the 31 earlier findings fixed, 3 partly. New: one blocker (the workbook still called the forecast a March 2021 forecast), 13 to fix and 13 minor. All changed in commit a496010.
- On a496010 (December 28, 2026): 429 tests passed; `compare.py` 1,599 cells on the final workbook and 1,243 on the frozen one, 0 misses; every workbook check passes in real Excel; 23 Power BI measure values, 0 wrong; memo 2 pages in Word; site has no sideways scrolling or console errors at four widths. History scan: 214 stored files, nothing found.
- Third and last round (another new agent): 210 figures checked, 0 differed; no blockers. 23 of 27 earlier points fixed, 4 partly; 4 wording points to fix and 7 minor. All changed. The main one: the texts now say Rogers promised more than $1 billion and reported $1 billion. No result moved. Three rounds are the limit, so no agent has checked these last sentences; the tests, both comparisons and the renders were rerun and pass.
- P1 on 35b3d38 (December 28, 2026). Working folder with the same content: 429 tests passed, none skipped. Fresh clone on GitHub's Linux machine (CI, green): 307 passed, 122 skipped because they need Excel; `build_db.py` 1,141 facts and 173 totals, 0 wrong; ruff clean. Fresh clone on this computer: `build_db.py` the same, `compare.py` 1,243 and 1,599 cells, 0 misses, but the tests did not run, because Windows Application Control blocked the clone's new `pytest.exe`. The block was left alone. The last fresh clone here that ran every test is bfb886a (396 passed, none skipped).
- P1, history scan of 35b3d38: 51 commits, 229 stored files, nothing found; only the noreply address. Frozen files match the tag.
- Site redesign (`97e6b32`, December 30, 2026): upgraded `site/index.html` and `site/favicon.svg` to a Cool Swiss-Bank Financial Broadsheet / Forensic M&A Audit Dossier with interactive 7-promise filter + filing citation drawers, synchronized Peer-Yardstick Switcher (`Peer Average` / `BCE` / `TELUS` / `No Yardstick`), forecast-vs-actuals variance bridge, and 4-stage verified audit pipeline strip. `uv run pytest tests/test_site.py tests/test_docs.py -q`: 164 passed (123 workbook-tied `<data>` tags, 0 skipped). Chrome CDP checks across 360px, 390px, 768px, and 1440px: 0 horizontal overflow, 0 console errors, lowest contrast 6.38:1, smallest text 12.0px, visible keyboard focus, updated `site/screenshots/1440.png` and `site/screenshots/390.png`.

## In progress
- Nothing.

## Next
- Coordinator: Vercel project (root directory `site`, framework "Other", no build command), licence, public repository, `STATUS.md`. If the address isn't https://deal-receipt.vercel.app, change the link in the README.
- Owner: `docs/OWNER_TASK.md`.
