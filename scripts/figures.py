"""Read figures from the final workbook by sheet, row id and column header. The deck, memo and Power BI tables use this."""
from pathlib import Path

import openpyxl

FINAL = Path(__file__).resolve().parent.parent / "model" / "final" / "deal_receipt.xlsx"


def load(path=FINAL):
    """{(sheet, row id, column header): value}. A header row has a title in A or B, no row id, and text in D."""
    book, out = openpyxl.load_workbook(path, data_only=True), {}
    for sheet in book.worksheets:
        header = ()
        for a, *cells in sheet.iter_rows(values_only=True):
            is_id = a not in (None, "", "Row id") and " " not in str(a)
            if not is_id:
                header = cells if (a or cells[0]) and len(cells) > 2 and isinstance(cells[2], str) else header
                continue
            for title, value in zip(header, cells, strict=False):
                if title and value not in (None, ""):
                    out[sheet.title, a, str(title)] = value
            out[sheet.title, a, "label"], out[sheet.title, a, "unit"] = cells[0], cells[1]
    return out
