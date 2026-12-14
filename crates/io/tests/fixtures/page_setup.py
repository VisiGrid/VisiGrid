"""Regenerate page_setup.xlsx (crates/io) and page_setup.xlsx (crates/cli).

    python3 crates/io/tests/fixtures/page_setup.py

Needs openpyxl. Excel leaves paperSize out of <pageSetup> when the paper is
Letter (1 is the schema default); openpyxl always writes it, so the "Report"
sheets are rewritten afterwards to match what Excel saves.
"""
import re
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.properties import PageSetupProperties

HERE = Path(__file__).resolve().parent


def fill(ws, rows, cols=4):
    ws.append([f"Head {c + 1}" for c in range(cols)])
    for r in range(1, rows):
        ws.append([r * (c + 1) for c in range(cols)])


def fit(ws, wide, tall):
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = wide
    ws.page_setup.fitToHeight = tall


def report(wb, rows):
    ws = wb.active
    ws.title = "Report"
    fill(ws, rows)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 1
    ws.print_area = f"A1:D{rows}"
    ws.print_title_rows = "1:1"
    return ws


def patch(path, edits):
    """Rewrite parts of a saved workbook: (part, pattern, replacement)."""
    parts = {}
    with zipfile.ZipFile(path) as z:
        for info in z.infolist():
            parts[info.filename] = z.read(info.filename)
    for name, pattern, replacement in edits:
        parts[name], n = re.subn(pattern, replacement, parts[name])
        assert n == 1, (name, pattern, n)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for filename, data in parts.items():
            z.writestr(zipfile.ZipInfo(filename, (2026, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)


# Excel leaves paperSize="1" out; "Report" is always the first sheet.
LETTER = ("xl/worksheets/sheet1.xml", rb' paperSize="1"', b"")


def io_fixture():
    wb = Workbook()
    report(wb, 40)

    ws = wb.create_sheet("Legal Fit")
    fill(ws, 10)
    ws.page_setup.paperSize = 5
    fit(ws, 1, 0)
    ws.print_options.gridLines = True

    ws = wb.create_sheet("A4 One Page")
    fill(ws, 10)
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "portrait"
    fit(ws, 1, 1)

    ws = wb.create_sheet("Tabloid")
    fill(ws, 10)
    ws.page_setup.paperSize = 3

    ws = wb.create_sheet("Scaled")
    fill(ws, 10)
    ws.page_setup.paperSize = 9
    ws.page_setup.scale = 75

    ws = wb.create_sheet("It's, mixed")
    fill(ws, 10)
    ws.print_title_rows = "1:2"
    ws.print_title_cols = "A:B"

    ws = wb.create_sheet("Two Areas")
    fill(ws, 10, 6)
    ws.print_area = "A1:B5,D1:E5"

    ws = wb.create_sheet("Plain")
    fill(ws, 10)

    ws = wb.create_sheet("Whole Cols")
    fill(ws, 12, 6)
    ws.print_area = "A1:C12"  # rewritten to whole columns below

    ws = wb.create_sheet("Deep Titles")
    fill(ws, 10)
    ws.print_title_rows = "3:3"

    ws = wb.create_sheet("Wide Fit")
    fill(ws, 10)
    fit(ws, 2, 3)

    ws = wb.create_sheet("Fit Tall")
    fill(ws, 10)
    fit(ws, 1, 4)

    ws = wb.create_sheet("A4 Fit Columns")
    fill(ws, 10)
    ws.page_setup.paperSize = 9
    fit(ws, 1, 0)

    path = HERE / "page_setup.xlsx"
    wb.save(path)
    # openpyxl cannot write a whole-column print area; Excel can.
    patch(path, [LETTER, ("xl/workbook.xml", rb"'Whole Cols'!\$A\$1:\$C\$12", rb"'Whole Cols'!$A:$C")])


def cli_fixture():
    """One sheet: landscape Letter, print area A1:D60 of 200 rows x 8 columns,
    row 1 repeated. Column F holds a marker outside the area."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    fill(ws, 200, 8)
    ws["F2"] = "OUTSIDE-MARKER"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 1
    ws.print_area = "A1:D60"
    ws.print_title_rows = "1:1"

    # A4, portrait, one page wide: the same as a sheet nobody set up, except
    # that somebody asked for it. 30 columns shrink below a readable size.
    ws = wb.create_sheet("Asked To Fit")
    fill(ws, 5, 30)
    ws.page_setup.paperSize = 9
    fit(ws, 1, 0)

    # Repeated rows that are valid in Excel but not the top rows that print:
    # row 1 is hidden, the band is rows 1:1.
    ws = wb.create_sheet("Hidden Title")
    fill(ws, 5)
    ws.row_dimensions[1].hidden = True
    ws.print_title_rows = "1:1"

    path = HERE.parents[2] / "cli" / "tests" / "fixtures" / "page_setup.xlsx"
    wb.save(path)
    patch(path, [LETTER])


if __name__ == "__main__":
    io_fixture()
    cli_fixture()
