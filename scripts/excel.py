"""Recalculate a workbook in the real Excel, save it, and report error cells and the Checks sheet.

    uv run python scripts/excel.py model/announcement/deal_receipt_2021.xlsx
"""
import sys
from contextlib import contextmanager
from pathlib import Path

import win32com.client

CELL_ERROR = -2146826300  # Excel's error values arrive as integers from here up: #NULL! to #N/A


@contextmanager
def open_workbook(path):
    """A hidden Excel of our own, so the owner's open files are never touched."""
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.Visible = app.DisplayAlerts = False
        book = app.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0)
        try:
            yield book
        finally:
            book.Close(SaveChanges=False)
    finally:
        app.Quit()


def recalculate(book):
    book.Application.Calculation = -4105  # automatic, data tables included
    book.Application.CalculateFullRebuild()


def grid(sheet):
    used = sheet.UsedRange
    values = used.Value if used.Count > 1 else ((used.Value,),)
    return used.Row, used.Column, values


def error_cells(book):
    found = []
    for sheet in book.Worksheets:
        top, left, values = grid(sheet)
        for r, line in enumerate(values):
            for c, value in enumerate(line):
                if type(value) is int and CELL_ERROR <= value <= CELL_ERROR + 100:
                    found.append(f"{sheet.Name}!{sheet.Cells(top + r, left + c).Address}")
    return found


def checks(book):
    return [line[:5] for line in grid(book.Worksheets("Checks"))[2][4:] if line[0]]


def receipt_checks(book):
    """The checks at the foot of Receipt, in the final workbook: id and 1 or 0."""
    if "Receipt" not in [sheet.Name for sheet in book.Worksheets]:
        return []
    lines = grid(book.Worksheets("Receipt"))[2]
    return [(line[0], line[5]) for line in lines if str(line[0]).startswith(("check_", "receipt_checks"))]


def main(path):
    with open_workbook(path) as book:
        recalculate(book)
        errors, lines, receipt = error_cells(book), checks(book), receipt_checks(book)
        book.RemovePersonalInformation = True  # Excel would save the owner's name in the file
        book.Worksheets(1).Activate()
        book.Save()
    for name, _, value, _, passed in lines:
        print(f"{'pass' if passed == 1 else 'FAIL'}  {name}" + ("" if value is None else f"  {value:.6f}"))
    for name, passed in receipt:
        print(f"{'pass' if passed == 1 else 'FAIL'}  Receipt: {name}")
    print(f"{len(errors)} error cells", *errors[:20])
    return 1 if errors or lines[-1][4] != 1 or any(passed != 1 for _, passed in receipt) else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
