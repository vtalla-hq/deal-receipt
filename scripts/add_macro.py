"""Put vba/*.bas into a copy of a workbook, run the macro in real Excel, and save it as .xlsm.

    uv run python scripts/add_macro.py model/source.xlsx model/deal_receipt.xlsm

Excel only lets a program add macros if a security setting is turned off. This writes the VBA
project file itself instead, so the setting stays as it is.
"""
import os
import re
import shutil
import signal
import sys
import tempfile
import threading
import uuid
import zipfile
from datetime import UTC
from pathlib import Path

import ms_ovba
import win32com.client
import win32process
from ms_dtyp.filetime import Filetime
from ms_ovba.Models.Entities.doc_module import DocModule
from ms_ovba.Models.Entities.reference import Reference
from ms_ovba.Models.Entities.reference_registered import ReferenceRegistered
from ms_ovba.Models.Entities.std_module import StdModule
from ms_ovba.Models.Fields.libid_reference import LibidReference
from ms_ovba.vbaProject import VbaProject
from ms_ovba.Views.project_ole_file import ProjectOleFile
from ms_ovba_compression.ms_ovba import MsOvba
from vba_compress import compress

ROOT = Path(__file__).resolve().parent.parent
CONTENT_TYPES, WORKBOOK_RELS = "[Content_Types].xml", "xl/_rels/workbook.xml.rels"
MACRO_ENABLED = 52


# The libraries every Excel macro project refers to. Excel finds them by id; the paths are only hints.
OFFICE = r"C:\Program Files\Microsoft Office\root"
VBA_DLL = OFFICE + r"\vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBE7.DLL"
LIBRARIES = [
    ("VBA", "000204EF-0000-0000-C000-000000000046", "4.2", VBA_DLL, "Visual Basic For Applications"),
    ("Excel", "00020813-0000-0000-C000-000000000046", "1.9", OFFICE + r"\Office16\EXCEL.EXE", "Microsoft Excel 16.0 Object Library"),
    ("stdole", "00020430-0000-0000-C000-000000000046", "2.0", r"C:\Windows\System32\stdole2.tlb", "OLE Automation"),
]
SHEET, WORKBOOK = "00020820-0000-0000-C000-000000000046", "00020819-0000-0000-C000-000000000046"


def vba_project(folder):
    MsOvba.compress = lambda self, data: compress(data)
    # Windows can't turn the year 1601 into a timestamp, so "no date" becomes 1970.
    dated = Filetime.from_msfiletime
    Filetime.from_msfiletime = classmethod(lambda cls, v: cls.fromtimestamp(0, UTC) if v == 0 else dated(v))
    project = VbaProject()
    project.project_id = "{9E394C0B-697E-4AEE-9FA6-446F51FB30DC}"
    # ms-ovba writes its files next to its sources, so it gets copies.
    blank = Path(ms_ovba.__file__).parent / "blank_files"
    for name, guid in (("Sheet1", SHEET), ("ThisWorkbook", WORKBOOK)):
        module = DocModule(name)
        module.add_file(str(shutil.copy(blank / f"{name}.cls", folder)))
        module.add_guid(uuid.UUID(guid))
        module.normalize_file()
        project.add_module(module)
    for path in sorted((ROOT / "vba").glob("*.bas")):
        module = StdModule(path.stem)
        module.add_file(str(shutil.copy(path, folder)))
        module.normalize_file()
        project.add_module(module)
    for name, guid, version, path, title in LIBRARIES:
        library = ReferenceRegistered(LibidReference(uuid.UUID(guid), version, "0", path, title))
        project.add_reference(Reference(library, name))
    here = os.getcwd()
    os.chdir(folder)
    try:
        ProjectOleFile.write_file(project)
    finally:
        os.chdir(here)
    return (folder / "vbaProject.bin").read_bytes()


def replace_once(text, old, new):
    if text.count(old) != 1:
        raise ValueError(f"expected one {old!r}, found {text.count(old)}")
    return text.replace(old, new)


def insert(workbook, project, target):
    with zipfile.ZipFile(workbook) as old, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            if name == CONTENT_TYPES:
                text = replace_once(data.decode(), "openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                    "ms-excel.sheet.macroEnabled.main+xml")
                data = replace_once(text, "</Types>", '<Override PartName="/xl/vbaProject.bin" ContentType='
                                    '"application/vnd.ms-office.vbaProject"/></Types>').encode()
            elif name == WORKBOOK_RELS:
                data = replace_once(data.decode(), "</Relationships>", '<Relationship Id="rIdVba" Type='
                                    '"http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                                    'Target="vbaProject.bin"/></Relationships>').encode()
            elif name == "xl/workbook.xml":
                text = data.decode()
                if "codeName=" not in text:
                    data = re.sub(r"<workbookPr\b", '<workbookPr codeName="ThisWorkbook"', text, count=1).encode()
            new.writestr(name, data)
        new.writestr("xl/vbaProject.bin", project)


def main(source, target):
    source, target = Path(source).resolve(), Path(target).resolve()
    with tempfile.TemporaryDirectory() as folder:
        folder = Path(folder)
        draft = folder / "draft.xlsm"
        insert(source, vba_project(folder), draft)
        app = win32com.client.DispatchEx("Excel.Application")
        # A macro that doesn't compile waits on a dialog nobody can see. End our own Excel if so.
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
        watchdog = threading.Timer(30, os.kill, (pid, signal.SIGTERM))
        watchdog.start()
        try:
            app.Visible = app.DisplayAlerts = False
            book = app.Workbooks.Open(str(draft), UpdateLinks=0)
            app.CalculateFullRebuild()
            app.Run(f"'{book.Name}'!RunScenarios")
            summary = [line for line in book.Worksheets("Summary").UsedRange.Value if line[0]]
            book.RemovePersonalInformation = True
            book.Worksheets(1).Activate()
            book.SaveAs(str(target), MACRO_ENABLED)
            book.Close(False)
        finally:
            watchdog.cancel()
            app.Quit()
    for line in summary:
        print(*(f"{v:.4f}" if isinstance(v, float) else v for v in line if v is not None), sep=" | ")


if __name__ == "__main__":
    main(*sys.argv[1:3])
