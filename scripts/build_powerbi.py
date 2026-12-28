"""Write the Power BI tables, load them with their measures into an Excel Data Model, and test every measure there.

    uv run python scripts/build_powerbi.py

Power BI Desktop and Excel share the measure language (DAX). Desktop can import powerbi/deal_receipt_model.xlsx
with its tables, link and measures: see powerbi/BUILD.md. That file stays out of git, because Excel writes the
Windows user folder into it. This needs Excel on Windows.
"""
import csv
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from scripts import figures

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "powerbi"
MODEL = OUT / "deal_receipt_model.xlsx"
PEERS = ("BCE", "TELUS")
LINKS = [("Fact", "doc_id", "Source", "doc_id")]


def tables(f):
    def receipt(row, column="Average"):
        return f["Receipt", row, column]

    def later(row):
        return f["Results", row, "Value"]

    def rows_of(sheet, columns, needs):
        ids = dict.fromkeys(row for name, row, column in f if name == sheet and column == needs)
        return [(row, f[sheet, row, "label"], f[sheet, row, "unit"], column, f[sheet, row, column])
                for row in ids for column in columns if (sheet, row, column) in f]

    revenue = later("Rogers.revenue.FY2022.RCI_AR23") + later("Shaw.revenue_wireline.FY2022.SHAW_AR22")
    basis = {
        "promised_savings": f["Receipt", "synergies", "promised"],
        "combined_revenue_2022": revenue,
        "combined_costs_2022": receipt("combined_costs_2022"),
        "combined_ebitda_2022": revenue - receipt("combined_costs_2022"),
        "rogers_ebitda_2022": f["Forecast", "actual_ebitda", "FY2022"],
        "actual_revenue_2024": f["Forecast", "revenue", "actual"],
        "actual_costs_2024": f["Forecast", "operating_costs", "actual"],
        "actual_ebitda_2024": f["Forecast", "ebitda", "actual"],
        "shaw_depreciation": receipt("shaw_depreciation"),
        "left_out_depreciation": -later("Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24"),
        "price": receipt("price"),
        "tax_rate": next(float(row["value"]) for row in read("assumptions.csv") if row["id"] == "general.tax_rate"),
        "cost_of_capital_low": receipt("cost_of_capital_low", "BCE"),
    }
    promises = [row for name, row, column in f if (name, column) == ("Receipt", "verdict")]
    facts = [row for name in ("facts_announcement.csv", "facts_later.csv") for row in read(name)]
    columns = ("entity", "statement", "line", "period", "value", "unit", "doc_id", "pdf_page")
    return {
        "Peer": (("peer", "cost_growth", "ebitda_growth", "margin_change"),
                 [(p, *(f["Peers", row, p] for row in ("cost_growth", "ebitda_growth", "margin_change"))) for p in PEERS]),
        "Basis": (tuple(basis), [tuple(basis.values())]),
        "Forecast": (("line", "label", "unit", "version", "value"),
                     rows_of("Forecast", ("forecast", "without_wireless", "actual"), "without_wireless")),
        "Yearly": (("line", "label", "unit", "year", "value"),
                   rows_of("Forecast", ("FY2022", "FY2023", "FY2024", "FY2025"), "FY2022")),
        "Promise": (("promise", "label", "verdict", "source"),
                    [(row, *(f.get(("Receipt", row, c), "") for c in ("label", "verdict", "source"))) for row in promises]),
        "Fact": (columns, [tuple(float(row[c]) if c in ("value", "pdf_page") else row[c] for c in columns)
                           for row in facts]),
        "Source": (("doc_id", "title", "issuer", "published", "url"),
                   [tuple(row[c] for c in ("doc_id", "title", "issuer", "published", "url")) for row in read("sources.csv")]),
    }


def read(name):
    with open(ROOT / "data" / name, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def measures():
    text = re.sub(r"^//.*$", "", (OUT / "measures.dax").read_text(encoding="utf-8"), flags=re.MULTILINE)
    blocks = [block.split("=", 1) for block in re.split(r"\n\s*\n", text.strip())]
    return {name.strip(): " ".join(formula.split()) for name, formula in blocks}


def expected(f):
    """What each measure must give, from the checked workbook: {(measure, peer or None): value}."""
    rows = {"Cost Test": "cost_test", "Margin Test": "margin_test", "Saving Verdict": "saving_verdict",
            "Extra EBITDA": "extra_ebitda", "Deal Return": "deal_return",
            "Deal Return After All Depreciation": "deal_return_full_depreciation"}
    out = {(measure, peer): f["Receipt", row, peer or "Average"]
           for measure, row in rows.items() for peer in (None, *PEERS)}
    out["Share Of Promise In Costs", None] = f["Receipt", "cost_test", "Average"] / f["Receipt", "synergies", "promised"]
    out["Gap To Cost Of Capital", None] = (
        f["Receipt", "deal_return_full_depreciation", "Average"] - f["Receipt", "cost_of_capital_low", "BCE"])
    out["Actual Less Forecast", "revenue"] = f["Forecast", "revenue", "difference"]
    out["Actual Less Forecast Share", "revenue"] = f["Forecast", "revenue", "difference_share"]
    out["Facts With A Page", None] = len(read("facts_announcement.csv")) + len(read("facts_later.csv"))
    return out


def main():
    import win32com.client  # here, so the tests can read tables() on Linux

    f = figures.load()
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.Visible = app.DisplayAlerts = False
        book = app.Workbooks.Add()
        first = book.Worksheets(1)
        for name, (header, rows) in tables(f).items():
            with open(OUT / f"{name}.csv", "w", newline="", encoding="utf-8") as out:
                csv.writer(out, lineterminator="\n").writerows([header, *rows])
            sheet = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
            sheet.Name = name
            area = sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows) + 1, len(header)))
            area.Value = [header, *rows]
            sheet.ListObjects.Add(1, area, None, 1).Name = name
        first.Name = "Measures"
        MODEL.unlink(missing_ok=True)
        book.SaveAs(str(MODEL), 51)
        for name in tables(f):
            book.Connections.Add2(name, "", f"WORKSHEET;{MODEL}", f"{MODEL.name}!{name}", 7, True, False)
        model = book.Model
        columns = {t.Name: {c.Name: c for c in t.ModelTableColumns} for t in model.ModelTables}
        for many, key, one, one_key in LINKS:
            model.ModelRelationships.Add(columns[many][key], columns[one][one_key])
        basis = next(t for t in model.ModelTables if t.Name == "Basis")
        for name, formula in measures().items():
            model.ModelMeasures.Add(name, basis, formula, model.ModelFormatGeneral)

        wrong = 0
        first.Range("A1:E1").Value = ["Measure", "Filter", "Excel's Data Model", "Workbook", "Same"]
        for row, ((name, pick), value) in enumerate(expected(f).items(), start=2):
            table = "[Forecast].[line]" if pick == "revenue" else "[Peer].[peer]"
            member = f',"{table}.&[{pick}]"' if pick else ""
            first.Cells(row, 1).Value, first.Cells(row, 2).Value = name, pick or "both peers"
            first.Cells(row, 3).Formula = f'=CUBEVALUE("ThisWorkbookDataModel","[Measures].[{name}]"{member})'
            first.Cells(row, 4).Value = value
        app.CalculateUntilAsyncQueriesDone()
        for row, ((name, pick), value) in enumerate(expected(f).items(), start=2):
            got = first.Cells(row, 3).Value
            same = got == value if isinstance(value, str) else isinstance(got, float) and abs(got - value) < 1e-6
            first.Cells(row, 5).Value = same
            wrong += not same
            print("pass" if same else "FAIL", name, pick or "both peers", got, value)
        first.Columns("A:E").AutoFit()
        first.Activate()
        book.RemovePersonalInformation = True
        book.Save()
        book.Close(SaveChanges=False)
    finally:
        app.Quit()
    print(f"{len(expected(f))} measure values tested in Excel's Data Model, {wrong} wrong")
    return 1 if wrong else 0


if __name__ == "__main__":
    sys.exit(main())
