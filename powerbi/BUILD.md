# The Power BI file

There is no `.pbix` file yet. Power BI Desktop wasn't installed on the computer this was built on. The tables, the link between them and the measures are done, and every measure was tested in Excel's Data Model, which runs the same formula language (DAX). The report page still has to be made by hand. The steps are below.

## Get the model
1. On Windows with Excel, run `uv run python scripts/build_powerbi.py`. It writes `powerbi/deal_receipt_model.xlsx` and ends with "23 measure values tested in Excel's Data Model, 0 wrong". Git ignores that file, because Excel stores the Windows user folder in it.
2. Install Power BI Desktop from the Microsoft Store. It's free and needs no account to open or save files.
3. In Desktop: **File > Import > Power Query, Power Pivot, Power View**. Choose the file and pick **Copy data**.
4. Check the model view: seven tables, one link (`Fact[doc_id]` to `Source[doc_id]`), and 11 measures under `Basis`.

If the import fails, load the CSV files in this folder with **Get data > Text/CSV**, add the link, and paste the measures from `measures.dax` one at a time with **New measure**.

## Make the page
1. **Slicer:** `Peer[peer]`. With nothing picked, measures show the average of both peers.
2. **Card:** `Saving Verdict`.
3. **Bar chart, "How much of the $1 billion shows up?":** `Cost Test` and `Margin Test`, with `Peer[peer]` on the axis. Add a constant line at 1,000 called "Rogers reported".
4. **Two cards side by side:** `Deal Return` and `Deal Return After All Depreciation`, as percentages. Never show the first without the second.
5. **Table, "Promised and got":** `Promise[label]`, `Promise[verdict]`, `Promise[source]`.
6. **Table, "Forecast against 2024":** `Forecast[label]`, `Actual Less Forecast`, `Actual Less Forecast Share`.
7. **Line chart:** `Yearly[year]` and `Yearly[value]`, filtered to one `Yearly[label]`.
8. **Text box:** "One deal and two peers isn't an experiment. Not investment advice. Not connected to Rogers or Shaw."

## Check it
Pick BCE, then TELUS. `Cost Test` must read 82, then 1,242, and 662 with nothing picked. `Deal Return After All Depreciation` must read 3.5%, 1.4% and 2.5%.

Save as `powerbi/deal_receipt.pbix`, take a screenshot, and record 30 seconds of switching the slicer. Power BI stays off the resume until that file exists.
