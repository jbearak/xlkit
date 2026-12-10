#!/usr/bin/env python3
"""Make xlkit's example workbooks and its test workbooks with openpyxl.

    python3 tools/make-examples.py

writes inst/extdata/*.xlsx (the workbooks xlkit_example() returns, which
docs/r.md describes) and tests/testthat/fixtures/*.xlsx (edge cases the
tests read). Every value is made up here. The files are reproducible:
the document dates and zip timestamps are fixed, so running the script
again changes nothing unless the script changed.

Needs openpyxl (tested with 3.1.5).
"""

import datetime as dt
import io
import os
import re
import struct
import sys
import zipfile

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXTDATA = os.path.join(ROOT, "inst", "extdata")
FIXTURES = os.path.join(ROOT, "tests", "testthat", "fixtures")
FIXED = dt.datetime(2024, 1, 1, 0, 0, 0)


def list_again(path, part, names):
    """List `part` again in the central directory of the zip at `path`,
    under each of `names`: entries that share one part's bytes."""
    data = bytearray(open(path, "rb").read())
    eocd = data.rfind(b"PK\x05\x06")
    _, _, _, n, _, size, offset, _ = struct.unpack("<IHHHHIIH", data[eocd:eocd + 22])
    directory = bytes(data[offset:offset + size])
    i, entry = 0, None
    while i < len(directory):
        name_len, extra_len, comment_len = struct.unpack("<HHH", directory[i + 28:i + 34])
        if directory[i + 46:i + 46 + name_len] == part.encode():
            entry = directory[i:i + 46]
        i += 46 + name_len + extra_len + comment_len
    assert entry is not None
    added = bytearray()
    for name in names:
        head = bytearray(entry)
        struct.pack_into("<HHH", head, 28, len(name.encode()), 0, 0)
        added += head + name.encode()
    count = n + len(names)
    out = data[:offset] + directory + added
    out += struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, count, count, size + len(added), offset, 0)
    open(path, "wb").write(out)


def save(wb, path, change=None, add=()):
    """Save `wb` to `path` with fixed dates, so the bytes are reproducible.
    `change(name, data)` may rewrite a part; `add` is (name, data) parts
    to add after the others."""
    wb.properties.creator = "xlkit tools/make-examples.py"
    wb.properties.created = FIXED
    wb.properties.modified = FIXED
    buf = io.BytesIO()
    wb.save(buf)
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "docProps/core.xml":
                # openpyxl stamps the save time into dcterms:modified.
                data = re.sub(
                    rb"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)",
                    rb"\g<1>2024-01-01T00:00:00Z\g<2>",
                    data,
                )
            if change is not None:
                data = change(info.filename, data)
            fixed = zipfile.ZipInfo(info.filename, date_time=(2024, 1, 1, 0, 0, 0))
            fixed.compress_type = zipfile.ZIP_DEFLATED
            out.writestr(fixed, data)
        for name, data in add:
            fixed = zipfile.ZipInfo(name, date_time=(2024, 1, 1, 0, 0, 0))
            fixed.compress_type = zipfile.ZIP_DEFLATED
            out.writestr(fixed, data)
    print("wrote", os.path.relpath(path, ROOT))


def header(ws, row, col, names, bold=True):
    for j, name in enumerate(names):
        cell = ws.cell(row=row, column=col + j, value=name)
        if bold:
            cell.font = Font(bold=True)


# --- report.xlsx -----------------------------------------------------------

def report():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scores"
    header(ws, 1, 1, ["id", "name", "score", "passed", "joined"])
    rows = [
        (1, "Ana", 91.5, True, dt.date(2024, 1, 15)),
        (2, "Ben", 78, False, dt.date(2024, 2, 3)),
        (3, "Chen", 85.2, True, dt.date(2024, 2, 20)),
        (4, "Dee", None, None, dt.date(2024, 3, 1)),
    ]
    for i, row in enumerate(rows, start=2):
        for j, value in enumerate(row, start=1):
            cell = ws.cell(row=i, column=j, value=value)
            if j == 5:
                cell.number_format = "yyyy-mm-dd"
    save(wb, os.path.join(EXTDATA, "report.xlsx"))


# --- births.xlsx -----------------------------------------------------------

REGIONS = ["North", "South", "East", "West", "Central"]
AGES = ["15-19", "20-24", "25-29", "30-34", "35-39", "40-44", "45-49"]
# Births per 1,000 women by age of mother, and each region's level.
ASFR = [38, 92, 118, 104, 56, 14, 2]
LEVEL = [1.05, 1.25, 0.9, 0.85, 1.0]


def births_sheet(wb, year, table_name):
    ws = wb.create_sheet(f"Births {year}")
    ws["B1"] = f"Births by region and age of mother, {year}"
    ws["B1"].font = Font(bold=True, size=14)
    ws["B2"] = "asfr is births per 1,000 women. Made-up data for xlkit's examples."
    ws["B2"].font = Font(italic=True)
    header(ws, 5, 2, ["region", "age", "women", "births", "asfr"])
    rows = []
    for r, region in enumerate(REGIONS):
        for a, age in enumerate(AGES):
            women = round((30000 + r * 4000) * (1 - 0.05 * a) * (1 + ((r * 3 + a * 5 + year) % 9 - 4) / 100))
            rate = ASFR[a] * LEVEL[r] * (1 - 0.02 * (year - 2023)) * (1 + ((r * 5 + a * 3 + year) % 7 - 3) / 100)
            rows.append((region, age, women, round(women * rate / 1000)))
    for i, (region, age, women, births) in enumerate(rows, start=6):
        ws.cell(row=i, column=2, value=region)
        ws.cell(row=i, column=3, value=age)
        ws.cell(row=i, column=4, value=women).number_format = "#,##0"
        ws.cell(row=i, column=5, value=births).number_format = "#,##0"
        ws.cell(row=i, column=6, value=births / women * 1000).number_format = "0.0"
    assert i == 40
    table = Table(displayName=table_name, ref="B5:F40")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.column_dimensions["B"].width = 12
    # The total fertility rate: five times the sum of the rates by age,
    # each from all regions' births and women of that age.
    tfr = 5 * sum(
        sum(row[3] for row in rows if row[1] == age) / sum(row[2] for row in rows if row[1] == age)
        for age in AGES
    )
    return sum(row[2] for row in rows), sum(row[3] for row in rows), tfr


def births():
    wb = openpyxl.Workbook()
    summary = wb.active
    summary.title = "Summary"
    w23, b23, t23 = births_sheet(wb, 2023, "Births2023")
    w24, b24, t24 = births_sheet(wb, 2024, "BirthsTable")
    header(summary, 1, 1, ["year", "women", "births", "tfr"])
    for i, (year, women, n, tfr) in enumerate([(2023, w23, b23, t23), (2024, w24, b24, t24)], start=2):
        summary.cell(row=i, column=1, value=year)
        summary.cell(row=i, column=2, value=women).number_format = "#,##0"
        summary.cell(row=i, column=3, value=n).number_format = "#,##0"
        summary.cell(row=i, column=4, value=round(tfr, 2)).number_format = "0.00"

    regions = wb.create_sheet("Regions")
    header(regions, 1, 1, ["region", "code", "area_km2"])
    for i, (region, code, area) in enumerate(
        zip(REGIONS, ["N", "S", "E", "W", "C"], [48210, 61375, 39940, 72068, 21533]),
        start=2,
    ):
        regions.cell(row=i, column=1, value=region)
        regions.cell(row=i, column=2, value=code)
        regions.cell(row=i, column=3, value=area).number_format = "#,##0"
    wb.defined_names["RegionList"] = DefinedName("RegionList", attr_text="Regions!$A$1:$C$6")

    notes = wb.create_sheet("Notes")
    notes["A1"] = "note"
    notes["A1"].font = Font(bold=True)
    notes["A2"] = "Every number in this workbook is made up."
    notes["A3"] = "Births 2023 and Births 2024 have the same layout: a title, a note, and a table in B5:F40."
    save(wb, os.path.join(EXTDATA, "births.xlsx"))


# --- messy.xlsx ------------------------------------------------------------

def messy():
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Headers"
    for col, name in zip("ABCE", ["Region", "Total", "Total", "Share %"]):
        ws[f"{col}1"] = name
    for i, (region, t1, t2, d, share) in enumerate(
        [("North", 120, 118, 3, 0.25), ("South", 95, 97, 1, 0.2), ("East", 210, 205, 4, 0.44),
         ("West", 52, 50, 2, 0.11)],
        start=2,
    ):
        ws[f"A{i}"] = region
        ws[f"B{i}"] = t1
        ws[f"C{i}"] = t2
        ws[f"D{i}"] = d
        ws[f"E{i}"] = share
        ws[f"E{i}"].number_format = "0%"

    ws = wb.create_sheet("Two-row header")
    ws["A1"] = "Household income by region"
    ws["A1"].font = Font(bold=True)
    ws["A2"] = "Thousands of dollars"
    ws["A4"] = "Region"
    ws.merge_cells("A4:A5")
    ws["B4"] = "Income"
    ws.merge_cells("B4:D4")
    ws["B4"].alignment = Alignment(horizontal="center")
    for col, year in zip("BCD", [2020, 2021, 2022]):
        ws[f"{col}5"] = year
    for i, (region, a, b, c) in enumerate(
        [("North", 61.2, 63.0, 64.8), ("South", 48.5, 49.9, 52.1), ("East", 70.4, 71.0, 73.6),
         ("West", 55.0, 56.3, 58.9)],
        start=6,
    ):
        ws[f"A{i}"] = region
        ws[f"B{i}"] = a
        ws[f"C{i}"] = b
        ws[f"D{i}"] = c

    ws = wb.create_sheet("Types")
    header(ws, 1, 1, ["id", "zip", "amount"], bold=False)
    zips = [2139, 10001, 60614, 94110, 98101, 1002, 30303]
    for i in range(2, 2005):
        ws.cell(row=i, column=1, value=i - 1)
        z = ws.cell(row=i, column=2, value=zips[i % len(zips)])
        z.number_format = "00000"
        if i == 2003:
            amount = "n/a"
        elif i == 2004:
            amount = "12,5"
        else:
            amount = round(((i * 7919) % 100000) / 100, 2)
        ws.cell(row=i, column=3, value=amount)

    ws = wb.create_sheet("Missing")
    header(ws, 1, 1, ["id", "name", "score", "rate"], bold=False)
    rows = [
        (1, "Ana", 12, 0.5),
        (2, "Ben", "NA", 0.25),
        (3, "Chen", 7, "#N/A"),
        (4, "Dee", ".", 0.75),
        (5, "Eve", -1, 0.1),
        (6, "Fay", "-", 0.3),
        (7, "Gus", 9, 0.45),
        (8, "Hal", 11, "#DIV/0!"),
        (9, "Ida", " NA ", 0.6),
    ]
    for i, row in enumerate(rows, start=2):
        for j, value in enumerate(row, start=1):
            # openpyxl stores the strings "#N/A" and "#DIV/0!" as error cells.
            ws.cell(row=i, column=j, value=value)
    assert ws["D4"].data_type == "e" and ws["D9"].data_type == "e"
    save(wb, os.path.join(EXTDATA, "messy.xlsx"))


# --- dates.xlsx and dates1904.xlsx ---------------------------------------------

def dates(epoch1904):
    wb = openpyxl.Workbook()
    if epoch1904:
        wb.epoch = CALENDAR_MAC_1904
    ws = wb.active
    ws.title = "Dates"
    header(ws, 1, 1, ["day", "stamp", "clock"])
    rows = [
        (dt.date(2024, 1, 15), dt.datetime(2024, 1, 15, 8, 30, 0), dt.time(8, 30, 0)),
        (dt.date(2024, 2, 29), dt.datetime(2024, 2, 29, 17, 5, 30), dt.time(17, 5, 30)),
        (dt.date(2024, 12, 31), dt.datetime(2024, 12, 31, 23, 59, 59), dt.time(23, 59, 59)),
    ]
    for i, (day, stamp, clock) in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=day).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=2, value=stamp).number_format = "yyyy-mm-dd hh:mm:ss"
        ws.cell(row=i, column=3, value=clock).number_format = "hh:mm"
    name = "dates1904.xlsx" if epoch1904 else "dates.xlsx"
    save(wb, os.path.join(EXTDATA, name))


# --- template.xlsx ---------------------------------------------------------

def template():
    wb = openpyxl.Workbook()
    cover = wb.active
    cover.title = "Cover"
    cover["B2"] = "Monthly report"
    cover["B2"].font = Font(bold=True, size=14, color="1F4E79")
    thin = Side(style="thin", color="808080")
    box = Border(top=thin, bottom=thin, left=thin, right=thin)
    fill = PatternFill("solid", fgColor="DDEBF7")
    for row, label in [(4, "Total"), (5, "As of")]:
        cover[f"B{row}"] = label
        cover[f"B{row}"].font = Font(bold=True)
        cover[f"C{row}"].border = box
        cover[f"C{row}"].fill = fill
    cover["C4"] = 0
    cover["C4"].number_format = "#,##0"
    cover["C5"].number_format = "d mmm yyyy"
    cover.column_dimensions["B"].width = 18
    cover.column_dimensions["C"].width = 16
    cover.sheet_properties.tabColor = "1F4E79"

    chart_sheet = wb.create_chartsheet("Chart")

    data = wb.create_sheet("Data")
    header(data, 1, 1, ["month", "value"])
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for i, month in enumerate(months, start=2):
        data.cell(row=i, column=1, value=month)
        data.cell(row=i, column=2, value=100 + (i * 37) % 60)
    data.freeze_panes = "A2"

    chart = BarChart()
    chart.title = "Value by month"
    chart.add_data(Reference(data, min_col=2, min_row=1, max_row=13), titles_from_data=True)
    chart.set_categories(Reference(data, min_col=1, min_row=2, max_row=13))
    chart_sheet.add_chart(chart)
    save(wb, os.path.join(EXTDATA, "template.xlsx"))


# --- test fixtures -----------------------------------------------------------

def edge():
    """Edge cases for tests/testthat: one sheet per topic."""
    wb = openpyxl.Workbook()

    # Serial numbers around Excel's 1900 leap-day bug, formatted as dates.
    ws = wb.active
    ws.title = "Early"
    ws["A1"] = "day"
    for i, serial in enumerate([1, 59, 60, 61, 0], start=2):
        ws.cell(row=i, column=1, value=serial).number_format = "yyyy-mm-dd"

    # Every Excel error, beside numbers.
    ws = wb.create_sheet("Errors")
    ws["A1"] = "x"
    ws["B1"] = "y"
    errors = ["#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!"]
    for i, err in enumerate(errors, start=2):
        ws.cell(row=i, column=1, value=err)
        ws.cell(row=i, column=2, value=i)

    # Columns whose cells mix types.
    ws = wb.create_sheet("Mixed")
    cols = {
        "num_text": [1, 2, "three", 4],
        "bool_num": [True, 1, False, 0],
        "date_num": [dt.date(2024, 1, 1), 5, None, None],
        "big": [1, 2, 3000000000, 4],
        "whole": [1, 2.0, 3, 4],
        "frac": [1, 2.5, 3, 4],
        "lgl": [True, False, None, True],
        "empty": [None, None, None, None],
        "spaces": ["a", "   ", "b", None],
        "neg": [-2147483647, 2147483647, 0, -5],
        "date_dttm": [dt.date(2024, 1, 1), dt.datetime(2024, 1, 2, 12, 0), None, None],
    }
    for j, (name, values) in enumerate(cols.items(), start=1):
        ws.cell(row=1, column=j, value=name)
        for i, value in enumerate(values, start=2):
            cell = ws.cell(row=i, column=j, value=value)
            if isinstance(value, dt.datetime):
                cell.number_format = "yyyy-mm-dd hh:mm"
            elif isinstance(value, dt.date):
                cell.number_format = "yyyy-mm-dd"

    # Number formats and how each reads.
    ws = wb.create_sheet("Formats")
    formats = [
        ("percent", "0.0%", 0.256),
        ("duration", "[h]:mm", 1.5),
        ("red", "[Red]0.00", 3.25),
        ("minsec", "mm:ss", 0.0010416666666666667),
        ("locale_date", "[$-409]d-mmm-yy;@", 45306),
        ("thousands", "#,##0", 1234567),
        ("zip", "00000", 2139),
        ("general", "General", 0.1),
        ("ampm", "h:mm AM/PM", 0.75),
        ("dttm", "yyyy-mm-dd hh:mm", 45306.5),
        ("quoted", '"Day "0', 7),
        ("daymonth", "d-mmm", 45306),
        ("builtin14", "mm-dd-yy", 45306),
        ("elapsed_s", "[ss]", 0.5),
        ("escaped", "0\\h", 12),
        ("sci", "0.00E+00", 12345.678),
    ]
    for j, (name, fmt, value) in enumerate(formats, start=1):
        ws.cell(row=1, column=j, value=name)
        ws.cell(row=2, column=j, value=value).number_format = fmt

    # A block with gaps, for range forms: data in B3:D8, a stray value in F10.
    ws = wb.create_sheet("Ranges")
    header(ws, 3, 2, ["a", "b", "c"], bold=False)
    for i in range(4, 9):
        ws.cell(row=i, column=2, value=i)
        ws.cell(row=i, column=3, value=f"r{i}")
        if i != 6:
            ws.cell(row=i, column=4, value=i * 1.5)
    ws["F10"] = "stray"
    wb.defined_names["Block"] = DefinedName("Block", attr_text="Ranges!$B$3:$D$8")

    # Header names: repeats, blanks, long text, odd characters.
    ws = wb.create_sheet("Names")
    names = ["Age at first birth", "Total", "total", None, "Share %", "2020", "#", "if", "Region"]
    for j, name in enumerate(names, start=1):
        if name is not None:
            ws.cell(row=1, column=j, value=name)
        ws.cell(row=2, column=j, value=j)
    ws.cell(row=1, column=10, value="Region")
    ws.cell(row=2, column=10, value=10)

    # An empty worksheet.
    wb.create_sheet("Empty")

    # A chart sheet plotting the Ranges block.
    cs = wb.create_chartsheet("Plot")
    chart = BarChart()
    chart.add_data(Reference(wb["Ranges"], min_col=2, min_row=3, max_row=8), titles_from_data=True)
    cs.add_chart(chart)

    # Typed-in text for the types = conversions.
    ws = wb.create_sheet("Text")
    header(ws, 1, 1, ["num", "int", "lgl", "date", "dttm", "time"], bold=False)
    rows = [
        (" 42 ", "7", "TRUE", "2024-03-01", "2024-03-01 14:30:00", "14:30"),
        ("1e3", "7.5", "false", "01/03/2024", "2024-03-01", "14:30:15"),
        ("12,5", "x", "yes", "2024-02-30", "soon", "noon"),
        (2.5, 3, 0, 45306, 45306.25, 0.5),
    ]
    for i, row in enumerate(rows, start=2):
        for j, value in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=value)

    save(wb, os.path.join(FIXTURES, "edge.xlsx"))


def edge1904():
    wb = openpyxl.Workbook()
    wb.epoch = CALENDAR_MAC_1904
    ws = wb.active
    ws.title = "Early"
    ws["A1"] = "day"
    # 0 is 1904-01-01; 60 is an ordinary day in the 1904 system.
    for i, serial in enumerate([0, 1, 60, 43844], start=2):
        ws.cell(row=i, column=1, value=serial).number_format = "yyyy-mm-dd"
    save(wb, os.path.join(FIXTURES, "edge1904.xlsx"))


def review():
    """Cases from the first review: tables without a header row or with only
    one, fractional seconds, conditional number formats, signed padding,
    reserved Stata words and a defined name in another script."""
    from openpyxl.workbook.defined_name import DefinedName

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tables"
    ws["A1"] = "a title above the tables"
    ws["A2"], ws["B2"] = 1, 2
    ws["A3"], ws["B3"] = 3, 4
    ws.add_table(Table(displayName="NoHeader", ref="A2:B3", headerRowCount=0))
    ws["D2"], ws["E2"] = "left", "right"
    ws.add_table(Table(displayName="OnlyHeader", ref="D2:E2"))
    wb.defined_names["Donn\u00e9es"] = DefinedName("Donn\u00e9es", attr_text="Tables!$A$2:$B$3")

    ws = wb.create_sheet("Stamps")
    ws["A1"] = "stamp"
    ws["A2"] = dt.datetime(2024, 1, 1, 0, 0, 0, 125000)
    ws["A2"].number_format = "yyyy-mm-dd hh:mm:ss.000"
    ws["A3"] = "unknown"

    ws = wb.create_sheet("Conditional")
    ws["A1"] = "x"
    for i, v in enumerate([100, 250], start=2):
        ws.cell(row=i, column=1, value=v).number_format = "[<1]yyyy-mm-dd;0"

    ws = wb.create_sheet("Padded")
    ws["A1"] = "code"
    for i, v in enumerate([-42, 7], start=2):
        ws.cell(row=i, column=1, value=v).number_format = "00000"

    ws = wb.create_sheet("Reserved")
    ws["A1"], ws["B1"] = "IF", "FLOAT"
    ws["A2"], ws["B2"] = 1, 2

    save(wb, os.path.join(FIXTURES, "review.xlsx"))


# A 1x1 PNG, for an image in a drawing (openpyxl's images need Pillow).
PNG = bytes.fromhex(
    "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
    "1f15c4890000000d49444154789c63f8cfc0f01f0005000201a5b8b1f30000000049454e44ae426082"
)


def features():
    """A template with the parts a load-and-save library may drop, for the
    tests of write_sheet() and write_cells(): a comment, a conditional
    format, data validation, defined names (one a print area), a merged
    title, a formula with a calculation chain, an Excel table, a chart
    that plots the table, a chart over a fixed range, and an image. Also
    written as a macro-enabled workbook without macros (.xlsm)."""
    from openpyxl.chart import LineChart
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Report"
    ws["A1"] = "Quarterly report"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:D1")
    ws["A3"], ws["A4"], ws["A5"] = "Total", "As of", "Approved"
    ws["B3"] = "=SUM(Data!B2:B13)"
    ws["B3"].number_format = "#,##0"
    thin = Side(style="thin", color="808080")
    ws["B4"].number_format = "#,##0.00"
    ws["B4"].font = Font(italic=True, color="C00000")
    ws["B4"].fill = PatternFill("solid", fgColor="FFF2CC")
    ws["B4"].border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws["A3"].comment = Comment("Filled in by the script.", "xlkit")
    ws.conditional_formatting.add(
        "B3:B10", CellIsRule(operator="greaterThan", formula=["100"], fill=PatternFill("solid", fgColor="FFC7CE"))
    )
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("B5")
    ws.column_dimensions["A"].width = 14
    ws.print_area = "A1:D20"
    wb.defined_names["Total"] = DefinedName("Total", attr_text="Report!$B$3")

    data = wb.create_sheet("Data")
    header(data, 1, 1, ["month", "value"], bold=False)
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for i, month in enumerate(months, start=2):
        data.cell(row=i, column=1, value=month)
        data.cell(row=i, column=2, value=10 * i)
        data.cell(row=i, column=4, value=i)
        data.cell(row=i, column=5, value=i * i)
    data["D1"], data["E1"] = "x", "y"
    data.add_table(Table(displayName="Sales", ref="A1:B13",
                         tableStyleInfo=TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)))

    bars = BarChart()
    bars.title = "Sales"
    bars.add_data(Reference(data, min_col=2, min_row=1, max_row=13), titles_from_data=True)
    bars.set_categories(Reference(data, min_col=1, min_row=2, max_row=13))
    ws.add_chart(bars, "F2")
    lines = LineChart()
    lines.title = "Fixed range"
    lines.add_data(Reference(data, min_col=5, min_row=1, max_row=13), titles_from_data=True)
    lines.set_categories(Reference(data, min_col=4, min_row=2, max_row=13))
    data.add_chart(lines, "G2")

    pic = (
        '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row>'
        '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/><xdr:pic><xdr:nvPicPr>'
        '<xdr:cNvPr id="9" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill>'
        '<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdImg1"/>'
        '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/>'
        '</a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
    )
    chain = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B3" i="1"/></calcChain>'
    )

    def change(name, data, macro=False):
        if name == "xl/drawings/drawing1.xml":
            data = data.replace(b"</xdr:wsDr>", pic.encode() + b"</xdr:wsDr>")
        elif name == "xl/drawings/_rels/drawing1.xml.rels":
            data = data.replace(b"</Relationships>", (
                b'<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                b'relationships/image" Target="../media/image1.png"/></Relationships>'))
        elif name == "xl/_rels/workbook.xml.rels":
            data = data.replace(b"</Relationships>", (
                b'<Relationship Id="rIdChain" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                b'relationships/calcChain" Target="calcChain.xml"/></Relationships>'))
        elif name == "[Content_Types].xml":
            data = data.replace(b"</Types>", (
                b'<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/calcChain.xml" '
                b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'))
            if macro:
                data = data.replace(
                    b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    b"application/vnd.ms-excel.sheet.macroEnabled.main+xml")
        return data

    add = [("xl/media/image1.png", PNG), ("xl/calcChain.xml", chain)]
    save(wb, os.path.join(FIXTURES, "features.xlsx"), change, add)
    save(wb, os.path.join(FIXTURES, "features.xlsm"), lambda n, d: change(n, d, macro=True), add)


def unsafe():
    """A worksheet whose second cell has no reference (r), whose place only
    the order of the cells gives: write_cells() must refuse it."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"], ws["B1"] = 1, 2

    def change(name, data):
        if name == "xl/worksheets/sheet1.xml":
            data = data.replace(b'<c r="B1"', b"<c", 1)
        return data

    save(wb, os.path.join(FIXTURES, "unsafe.xlsx"), change)


def inherited():
    """Cells without a style of their own in a styled column and a styled
    row, which show the column's or the row's format."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.column_dimensions["A"].font = Font(italic=True)
    ws.column_dimensions["A"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["A1"] = 5
    ws.row_dimensions[3].font = Font(bold=True)
    ws["B3"] = 7
    path = os.path.join(FIXTURES, "inherited.xlsx")
    save(wb, path)
    # The same workbook with the row's flag spelled "true", which the
    # schema allows as well as "1".
    src = zipfile.ZipFile(path)
    out_path = os.path.join(FIXTURES, "inherited-true.xlsx")
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as out:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                assert b'customFormat="1"' in data
                data = data.replace(b'customFormat="1"', b'customFormat="true"')
            out.writestr(info, data)
    print("wrote", os.path.relpath(out_path, ROOT))


def hostile():
    """Small workbooks that claim far more than they hold, which xlkit
    must refuse or handle without running out of memory or time."""
    # Two births counts at opposite corners of the sheet: a block of
    # 17 billion cells, nearly all empty.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sparse"
    ws["A1"] = 120
    ws["XFD1048576"] = 98
    save(wb, os.path.join(FIXTURES, "sparse.xlsx"))

    # Two shared strings whose part says there are a hundred trillion.
    # openpyxl writes the strings inline, so they are moved into the part.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"], ws["A2"] = "births", "deaths"
    sst = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" '
        b'uniqueCount="100000000000000"><si><t>births</t></si><si><t>deaths</t></si></sst>'
    )

    def count(name, data):
        if name == "xl/worksheets/sheet1.xml":
            for i, text in enumerate([b"births", b"deaths"]):
                old = b't="inlineStr"><is><t>' + text + b"</t></is>"
                assert old in data
                data = data.replace(old, b't="s"><v>' + str(i).encode() + b"</v>")
        elif name == "xl/_rels/workbook.xml.rels":
            data = data.replace(b"</Relationships>", (
                b'<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                b'relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>'))
        elif name == "[Content_Types].xml":
            data = data.replace(b"</Types>", (
                b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                b'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'))
        return data

    save(wb, os.path.join(FIXTURES, "sst-count.xlsx"), count, [("xl/sharedStrings.xml", sst)])

    # An Excel table that says it covers the whole sheet.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["year", "births"])
    for year, births in [(2021, 120), (2022, 98), (2023, 105)]:
        ws.append([year, births])
    ws.add_table(Table(displayName="Births", ref="A1:B4"))

    def whole(name, data):
        if name.startswith("xl/tables/"):
            data = data.replace(b'ref="A1:B4"', b'ref="A1:XFD1048576"')
        return data

    save(wb, os.path.join(FIXTURES, "big-table.xlsx"), whole)

    # A defined name that says it covers the whole sheet, over four rows
    # of births.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["year", "births"])
    for year, births in [(2021, 120), (2022, 98), (2023, 105)]:
        ws.append([year, births])
    wb.defined_names["Everything"] = DefinedName("Everything", attr_text="Data!$A$1:$XFD$1048576")
    save(wb, os.path.join(FIXTURES, "big-name.xlsx"))

    # One shared string of 100,000 characters shown in 2,000 cells: 200
    # million characters if each cell kept its own copy.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in range(1, 2001):
        ws.cell(row=row, column=1, value="x")
    long_text = b"births " * 14285 + b"births"
    sst = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2000" '
        b'uniqueCount="1"><si><t>' + long_text + b"</t></si></sst>"
    )

    def shared(name, data):
        if name == "xl/worksheets/sheet1.xml":
            old = b't="inlineStr"><is><t>x</t></is>'
            assert data.count(old) == 2000
            data = data.replace(old, b't="s"><v>0</v>')
        elif name == "xl/_rels/workbook.xml.rels":
            data = data.replace(b"</Relationships>", (
                b'<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                b'relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>'))
        elif name == "[Content_Types].xml":
            data = data.replace(b"</Types>", (
                b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                b'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'))
        return data

    save(wb, os.path.join(FIXTURES, "repeated-string.xlsx"), shared, [("xl/sharedStrings.xml", sst)])

    # A styles part that unzips to 257 MiB, nearly all of it one XML
    # comment, from a file of a few hundred kilobytes. Its zip entry
    # gives its true size.
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.active["A1"] = 120
    pad = b"<!--" + b" " * (257 << 20) + b"-->"

    def inflate(name, data):
        if name == "xl/styles.xml":
            data = data.replace(b"<numFmts", pad + b"<numFmts", 1)
        return data

    save(wb, os.path.join(FIXTURES, "inflated-styles.xlsx"), inflate)

    # One number format of a mebibyte that 300 cell formats use: a styles
    # part of a mebibyte, which a reader that gives each cell format its
    # own copy of the format would turn into 300 MiB, past xlkit's budget.
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.active["A1"] = 120
    code = b"0" + b" " * (1 << 20)
    xfs = b'<xf numFmtId="164" fontId="0" fillId="0" borderId="0"/>' * 300

    def shared_format(name, data):
        if name == "xl/styles.xml":
            data = re.sub(rb"<numFmts[^>]*/>|<numFmts.*?</numFmts>", b"", data, flags=re.S)
            data = data.replace(b"<fonts", b'<numFmts count="1"><numFmt numFmtId="164" formatCode="'
                                + code + b'"/></numFmts><fonts', 1)
            data = re.sub(rb'<cellXfs count="\d+">', b'<cellXfs count="301">', data)
            data = data.replace(b"</cellXfs>", xfs + b"</cellXfs>", 1)
        return data

    save(wb, os.path.join(FIXTURES, "shared-format.xlsx"), shared_format)

    # Three sheets, each with births counts at two corners of a block of
    # just under ten million cells: each passes alone, but not together.
    wb = openpyxl.Workbook()
    for k in range(3):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = f"Births {2021 + k}"
        ws["A1"] = 120 + k
        ws["XFD610"] = 98 + k
    save(wb, os.path.join(FIXTURES, "sparse-sheets.xlsx"))

    # Shared strings of about ten kilobytes, hard to compress, that claim
    # two million strings: few enough for the part's compressed size, far
    # more than it holds.
    import random
    rng = random.Random(1)
    letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
    noise = "".join(rng.choice(letters) for _ in range(14000)).encode()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"], ws["A2"] = "births", "deaths"
    sst = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" '
        b'uniqueCount="2000000"><!--' + noise + b'--><si><t>births</t></si><si><t>deaths</t></si></sst>'
    )
    save(wb, os.path.join(FIXTURES, "sst-claim.xlsx"), count, [("xl/sharedStrings.xml", sst)])

    # A workbook whose sheet declares its own namespace prefix.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Births"
    ws.append(["year", "births"])
    ws.append([2023, 105])

    def own_prefix(name, data):
        if name == "xl/workbook.xml":
            old = b'<sheet name="Births"'
            assert old in data
            data = data.replace(old, b'<x:sheet xmlns:x="http://schemas.openxmlformats.org/'
                                b'spreadsheetml/2006/main" name="Births"')
            data = re.sub(rb"<calcPr[^>]*/>", b"", data)
            data = data.replace(b"<sheets>", b'<x:sheets xmlns:x="http://schemas.openxmlformats.org/'
                                b'spreadsheetml/2006/main">').replace(b"</sheets>", b"</x:sheets>")
        return data

    save(wb, os.path.join(FIXTURES, "sheet-prefix.xlsx"), own_prefix)

    # A formula on one sheet, births on another, and a calculation chain
    # relationship that points at the births sheet.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Total"
    ws["A1"] = "=SUM(Births!B2:B3)"
    births = wb.create_sheet("Births")
    births.append(["year", "births"])
    births.append([2022, 98])
    births.append([2023, 105])

    def chain(name, data):
        if name == "xl/_rels/workbook.xml.rels":
            data = data.replace(b"</Relationships>", (
                b'<Relationship Id="rIdChain" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                b'relationships/calcChain" Target="worksheets/sheet2.xml"/></Relationships>'))
        return data

    save(wb, os.path.join(FIXTURES, "chain-target.xlsx"), chain)

    # A workbook part whose zip entry says it is a pebibyte when unzipped
    # (in a ZIP64 extra field), though it is a few hundred bytes.
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.active["A1"] = 120
    path = os.path.join(FIXTURES, "zip64-size.xlsx")
    save(wb, path)
    b = bytearray(open(path, "rb").read())
    end = b.rfind(b"PK\x05\x06")
    cd_size, cd_off = struct.unpack("<II", b[end + 12:end + 20])
    i = cd_off
    while True:
        assert b[i:i + 4] == b"PK\x01\x02"
        nlen, elen, clen = struct.unpack("<HHH", b[i + 28:i + 34])
        if b[i + 46:i + 46 + nlen] == b"xl/workbook.xml":
            break
        i += 46 + nlen + elen + clen
    b[i + 24:i + 28] = struct.pack("<I", 0xFFFFFFFF)
    b[i + 30:i + 32] = struct.pack("<H", elen + 12)
    at = i + 46 + nlen + elen
    b[at:at] = struct.pack("<HHQ", 1, 8, 1 << 50)
    b[end + 12 + 12:end + 16 + 12] = struct.pack("<I", cd_size + 12)
    with open(path, "wb") as f:
        f.write(b)

    # A sheet whose relationship id is written with another prefix and
    # spaces around its `=`, as XML allows.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Births"
    ws.append(["year", "births"])
    ws.append([2023, 105])

    def spaced_id(name, data):
        if name == "xl/workbook.xml":
            data, n = re.subn(rb'(<sheet [^>]*?)r:id="rId1"', rb'\g<1>rel:id = "rId1" xmlns:rel="http://'
                              rb'schemas.openxmlformats.org/officeDocument/2006/relationships"', data)
            assert n == 1
        return data

    save(wb, os.path.join(FIXTURES, "spaced-id.xlsx"), spaced_id)

    # A sheet whose tag does not say which part holds it.
    def no_id(name, data):
        if name == "xl/workbook.xml":
            data, n = re.subn(rb'(<sheet [^>]*?) r:id="rId1"', rb"\g<1>", data)
            assert n == 1
        return data

    save(wb, os.path.join(FIXTURES, "no-id.xlsx"), no_id)

    # Two sheets, each with births at two corners and its own name for a
    # block of about five million cells around them: each block passes
    # alone, but not together.
    wb = openpyxl.Workbook()
    for k in range(2):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = f"Births {2023 + k}"
        ws["A1"] = 105 + k
        ws["B2"] = 98 + k
        ws.defined_names.add(DefinedName("Block", attr_text=f"'{ws.title}'!$A$1:$CV$51000"))
    save(wb, os.path.join(FIXTURES, "sparse-names.xlsx"))

    # A header row with one merged range listed 200,000 times, and others
    # that overlap it, which Excel never writes.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Births"
    ws.append(["Births", None, None, "year"])
    ws.append([105, 98, 101, 2023])
    merges = [b'<mergeCell ref="A1:B1"/>'] * 200000 + [b'<mergeCell ref="A1:C1"/>', b'<mergeCell ref="B1:C1"/>']

    def repeated_merges(name, data):
        if name == "xl/worksheets/sheet1.xml":
            cells = b'<mergeCells count="%d">' % len(merges) + b"".join(merges) + b"</mergeCells>"
            data = data.replace(b"</sheetData>", b"</sheetData>" + cells)
        return data

    save(wb, os.path.join(FIXTURES, "repeated-merges.xlsx"), repeated_merges)

    # 3,000 sheets that are all one sheet part, which holds one births count.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S1"
    ws["A1"] = 105
    n = 3000

    def many_sheets(name, data):
        if name == "xl/workbook.xml":
            one = re.search(rb'<sheet [^>]*/>', data).group(0)
            assert b'name="S1"' in one and b'sheetId="1"' in one and b'r:id="rId1"' in one
            all_ = b"".join(
                one.replace(b'name="S1"', b'name="S%d"' % k).replace(b'sheetId="1"', b'sheetId="%d"' % k)
                .replace(b'r:id="rId1"', b'r:id="rIdS%d"' % k)
                for k in range(1, n + 1))
            data = data.replace(one, all_)
        elif name == "xl/_rels/workbook.xml.rels":
            rel = (b'<Relationship Id="rIdS%d" Type="http://schemas.openxmlformats.org/officeDocument/'
                   b'2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>')
            data = data.replace(b"</Relationships>", b"".join(rel % k for k in range(1, n + 1))
                                + b"</Relationships>")
        return data

    save(wb, os.path.join(FIXTURES, "shared-part.xlsx"), many_sheets)

    # Two sheets with one name, in different cases.
    wb = openpyxl.Workbook()
    wb.active.title = "Births"
    wb.active["A1"] = 105
    wb.create_sheet("Deaths")["A1"] = 40

    def same_name(name, data):
        if name == "xl/workbook.xml":
            assert b'name="Deaths"' in data
            data = data.replace(b'name="Deaths"', b'name="BIRTHS"')
        return data

    save(wb, os.path.join(FIXTURES, "same-name.xlsx"), same_name)

    # An array formula and a merged range whose refs are in lower case, as
    # openpyxl reads them, and a merged range whose ref cannot be read.
    def ranges_book():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Births"
        ws["B1"], ws["B2"] = 105, 98
        ws["A1"] = ArrayFormula(ref="A1:A2", text="=B1:B2*2")
        ws["C1"] = "Births"
        ws.merge_cells("C1:D1")
        return wb

    def lower_ranges(name, data):
        if name == "xl/worksheets/sheet1.xml":
            assert b'ref="A1:A2"' in data and b'ref="C1:D1"' in data
            data = data.replace(b'ref="A1:A2"', b'ref="a1:a2"').replace(b'ref="C1:D1"', b'ref="c1:d1"')
        return data

    save(ranges_book(), os.path.join(FIXTURES, "lower-ranges.xlsx"), lower_ranges)

    def unreadable_merge(name, data):
        if name == "xl/worksheets/sheet1.xml":
            assert b'ref="C1:D1"' in data
            data = data.replace(b'ref="C1:D1"', b'ref="C1:D"')
        return data

    save(ranges_book(), os.path.join(FIXTURES, "unreadable-merge.xlsx"), unreadable_merge)

    # Three more names for the bytes of the styles part. An edit copied
    # each, and the checks unzipped each: one part listed thousands of
    # times took minutes or filled the disk.
    wb = openpyxl.Workbook()
    wb.active["A1"] = 105
    path = os.path.join(FIXTURES, "overlapping-entries.xlsx")
    save(wb, path)
    list_again(path, "xl/styles.xml", ["xl/a/styles.xml", "xl/b/styles.xml", "docProps/copy.xml"])


def scoped_names():
    """Births by year on two sheets, each with its own name LocalBlock for
    its block, and a workbook name for the first year on B."""
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "A"
    b = wb.create_sheet("B")
    for ws, rows in [(a, [(2021, 120), (2022, 98)]), (b, [(2023, 105), (2024, 101)])]:
        ws.append(["year", "births"])
        for row in rows:
            ws.append(row)
        ws.defined_names.add(DefinedName("LocalBlock", attr_text=f"{ws.title}!$A$1:$B$3"))
    # Each sheet's Other is the other sheet's block, so a name's sheet is
    # not the sheet its cells are on.
    a.defined_names.add(DefinedName("Other", attr_text="B!$A$1:$B$3"))
    b.defined_names.add(DefinedName("Other", attr_text="A!$A$1:$B$3"))
    wb.defined_names["FirstYear"] = DefinedName("FirstYear", attr_text="B!$A$2")
    # Excel matches sheet names in either case.
    wb.defined_names["LowerB"] = DefinedName("LowerB", attr_text="b!$A$1:$B$3")
    # A name only A has.
    a.defined_names.add(DefinedName("OnlyA", attr_text="A!$A$1:$B$2"))
    # A sheet with no name of its own.
    c = wb.create_sheet("C")
    c.append(["year", "births"])
    c.append([2025, 99])
    save(wb, os.path.join(FIXTURES, "scoped-names.xlsx"))


def edit_tables():
    """Workbooks whose tables an edit must find as the reader does, and
    a workbook whose sheet part an added sheet must not repeat in another
    case."""
    rel_table = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"

    def births_book():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Births"
        for row in [["year", "births"], [2021, 120], [2022, 98]]:
            ws.append(row)
        ws.add_table(Table(displayName="BirthsTable", ref="A1:B3"))
        deaths = wb.create_sheet("Deaths")
        for row in [["year", "deaths"], [2021, 40], [2022, 41]]:
            deaths.append(row)
        return wb

    # Deaths' relationships name the Births table, which Deaths does not
    # list in its tableParts.
    stale_rels = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                  b'<Relationship Id="rId1" Type="' + rel_table + b'" Target="/xl/tables/table1.xml"/>'
                  b"</Relationships>")
    save(births_book(), os.path.join(FIXTURES, "stale-table.xlsx"),
         add=[("xl/worksheets/_rels/sheet2.xml.rels", stale_rels)])

    # Deaths lists the Births table in its tableParts too.
    def listed(name, data):
        if name == "xl/worksheets/sheet2.xml":
            data = data.replace(b"</worksheet>", b'<tableParts count="1"><tablePart '
                                b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                                b'r:id="rId1"/></tableParts></worksheet>')
        return data

    save(births_book(), os.path.join(FIXTURES, "two-sheet-table.xlsx"), listed,
         add=[("xl/worksheets/_rels/sheet2.xml.rels", stale_rels)])

    # A table whose ref is in lower case, as the reader reads it.
    def lower(name, data):
        if name == "xl/tables/table1.xml":
            assert data.count(b'ref="A1:B3"') == 2
            data = data.replace(b'ref="A1:B3"', b'ref="a1:b3"')
        return data

    save(births_book(), os.path.join(FIXTURES, "lower-table.xlsx"), lower)

    # The Births table named by 20,000 relationships, each listed in
    # tableParts, its part padded to a megabyte: 20 GB if each were read.
    n = 20000

    def repeated(name, data):
        if name == "xl/worksheets/_rels/sheet1.xml.rels":
            assert b'Id="rId1"' in data
            more = b"".join(b'<Relationship Id="rT%d" Type="%s" Target="/xl/tables/table1.xml"/>' % (i, rel_table)
                            for i in range(n))
            data = data.replace(b"</Relationships>", more + b"</Relationships>")
        elif name == "xl/worksheets/sheet1.xml":
            more = b"".join(b'<tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
                            b'relationships" r:id="rT%d"/>' % i for i in range(n))
            assert b"</tableParts>" in data
            data = data.replace(b"</tableParts>", more + b"</tableParts>")
        elif name == "xl/tables/table1.xml":
            data = data.replace(b"</table>", b"<!--" + b" " * (1 << 20) + b"--></table>")
        return data

    save(births_book(), os.path.join(FIXTURES, "repeated-table.xlsx"), repeated)

    # The one sheet's part is named Sheet1.xml, capitalized.
    wb = openpyxl.Workbook()
    wb.active.title = "Births"
    wb.active["A1"] = 120
    save_to = os.path.join(FIXTURES, "capital-part.xlsx")

    def capital(name, data):
        return data.replace(b"worksheets/sheet1.xml", b"worksheets/Sheet1.xml")

    buf = io.BytesIO()
    wb.save(buf)
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    with zipfile.ZipFile(save_to, "w", zipfile.ZIP_DEFLATED) as out:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "docProps/core.xml":
                data = re.sub(rb"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:(?:created|modified)>)",
                              rb"\g<1>2024-01-01T00:00:00Z\g<2>", data)
            fixed = zipfile.ZipInfo(capital(None, info.filename.encode()).decode(), date_time=(2024, 1, 1, 0, 0, 0))
            fixed.compress_type = zipfile.ZIP_DEFLATED
            out.writestr(fixed, capital(info.filename, data))
    print("wrote", os.path.relpath(save_to, ROOT))


def edit_encodings():
    """Workbooks an edit must refuse or keep as they are: parts not in
    UTF-8, a row that rebinds the cells' namespace, and a cell whose
    explicit s="0" overrides its column's format."""
    main_ns = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    sheet = "xl/worksheets/sheet1.xml"

    def births_sheet():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Births"
        for row in [["year", "births"], [2021, 120], [2022, 98]]:
            ws.append(row)
        return wb

    def declare(enc):
        def change(name, data):
            if name == sheet:
                data = re.sub(rb"^<\?xml[^>]*\?>", b"", data)
                data = b'<?xml version="1.0" encoding="' + enc + b'"?>' + data
            return data
        return change

    # The sheet says it is in ISO-8859-1; text written as UTF-8 would be
    # misread.
    save(births_sheet(), os.path.join(FIXTURES, "latin1-sheet.xlsx"), declare(b"ISO-8859-1"))

    # The table part is in UTF-16, so an edit reading it as UTF-8 would
    # find no table and clear its cells while the table stayed.
    wb = births_sheet()
    wb.active.add_table(Table(displayName="BirthsTable", ref="A1:B3"))

    def utf16(name, data):
        if name == "xl/tables/table1.xml":
            data = re.sub(rb"^<\?xml[^>]*\?>", b"", data)
            data = ('<?xml version="1.0" encoding="UTF-16"?>' + data.decode()).encode("utf-16")
        return data

    save(wb, os.path.join(FIXTURES, "utf16-table.xlsx"), utf16)

    # The first row's cells use s: for SpreadsheetML and the row makes
    # another namespace the default, so an unprefixed <c> written there
    # would not be a cell.
    def rebound(name, data):
        if name == sheet:
            start = data.index(b"<row ")
            end = data.index(b"</row>", start) + len(b"</row>")
            row = data[start:end].replace(b"<", b"<s:").replace(b"<s:/", b"</s:")
            row = row.replace(b"<s:row ", b'<s:row xmlns:s="' + main_ns +
                              b'" xmlns="urn:example:annotations" ', 1)
            data = data[:start] + row + data[end:]
        return data

    save(births_sheet(), os.path.join(FIXTURES, "rebound-row.xlsx"), rebound)

    # Column B shows rates as percentages; B2 says s="0" to show General.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rates"
    ws.column_dimensions["B"].number_format = "0.00%"
    ws.append(["age", "asfr"])
    ws.append([25, 0.105])

    def zero(name, data):
        if name == sheet:
            old = b'r="B2" t="n"'
            assert old in data
            data = data.replace(old, b'r="B2" s="0" t="n"')
        return data

    save(wb, os.path.join(FIXTURES, "zero-style.xlsx"), zero)


def element_counts():
    """Small workbooks with cells past Excel's last row or column, or with
    more of one kind of element than xlkit reads from a part their size,
    and a sheet whose rows say which they are only by their order."""
    many = (1 << 20) + 1000
    sheet = "xl/worksheets/sheet1.xml"

    def births_sheet():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Births"
        for row in [["year", "births"], [2021, 120], [2022, 98]]:
            ws.append(row)
        return wb

    def sheet_data(body):
        def change(name, data):
            if name == sheet:
                data = re.sub(rb"<sheetData>.*</sheetData>", body, data, flags=re.S)
            return data
        return change

    # A cell without a reference goes after the one before it: here, one
    # column past XFD.
    save(births_sheet(), os.path.join(FIXTURES, "past-last-column.xlsx"),
         sheet_data(b'<sheetData><row r="1"><c r="XFD1"><v>1</v></c><c><v>2</v></c></row></sheetData>'))
    save(births_sheet(), os.path.join(FIXTURES, "past-last-row.xlsx"),
         sheet_data(b'<sheetData><row r="1048577"><c r="A1048577"><v>1</v></c></row></sheetData>'))

    def more(part, close, element):
        def change(name, data):
            if name == part:
                assert close in data
                data = data.replace(close, element * many + close, 1)
            return data
        return change

    # openpyxl writes text inline, so the shared strings are added.
    sst = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" '
           b'uniqueCount="1"><si><t>births</t></si>' + b"<si/>" * many + b"</sst>")

    def strings(name, data):
        if name == "xl/_rels/workbook.xml.rels":
            data = data.replace(b"</Relationships>", (
                b'<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                b'relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>'))
        elif name == "[Content_Types].xml":
            data = data.replace(b"</Types>", (
                b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
                b'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'))
        return data

    save(births_sheet(), os.path.join(FIXTURES, "many-strings.xlsx"), strings,
         [("xl/sharedStrings.xml", sst)])
    save(births_sheet(), os.path.join(FIXTURES, "many-fonts.xlsx"),
         more("xl/styles.xml", b"</fonts>", b"<font/>"))

    def names(name, data):
        if name == "xl/workbook.xml":
            listed = b'<definedName name="Births">Births!$B$2</definedName>' * many
            data = re.sub(rb"<definedNames\s*/>", b"", data)
            assert b"</sheets>" in data and b"definedName" not in data
            data = data.replace(b"</sheets>", b"</sheets><definedNames>" + listed + b"</definedNames>", 1)
        return data

    save(births_sheet(), os.path.join(FIXTURES, "many-names.xlsx"), names)

    def merges(name, data):
        if name == sheet:
            cells = b'<mergeCells>' + b'<mergeCell ref="C1:D1"/>' * many + b"</mergeCells>"
            data = data.replace(b"</sheetData>", b"</sheetData>" + cells, 1)
        return data

    save(births_sheet(), os.path.join(FIXTURES, "many-merges.xlsx"), merges)

    # The relationship names a styles part not called styles.xml, which
    # holds millions of tiny elements in its fonts: the edit counts the
    # part it reads, whatever its name.
    looks = {}

    def renamed_styles(name, data):
        if name == "xl/styles.xml":
            assert b"</fonts>" in data
            looks["xl/look.xml"] = data.replace(b"</fonts>", b"<a/>" * ((1 << 22) + 1000) + b"</fonts>", 1)
        elif name == "xl/_rels/workbook.xml.rels":
            assert b'Target="styles.xml"' in data
            data = data.replace(b'Target="styles.xml"', b'Target="look.xml"', 1)
        return data

    wb = births_sheet()
    buf = io.BytesIO()
    wb.save(buf)
    renamed_styles("xl/styles.xml", zipfile.ZipFile(buf).read("xl/styles.xml"))
    save(births_sheet(), os.path.join(FIXTURES, "renamed-styles.xlsx"), renamed_styles,
         [("xl/look.xml", looks["xl/look.xml"])])

    # The second row has no r, so it is row 2 only because it follows row 1.
    save(births_sheet(), os.path.join(FIXTURES, "row-without-ref.xlsx"),
         sheet_data(b'<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>year</t></is></c></row>'
                    b'<row/><row r="3"><c r="A3"><v>2022</v></c></row></sheetData>'))


def ids_and_repeats():
    """Small workbooks whose ids are the largest an unsigned int holds,
    whose chart repeats a formula or whose sheet repeats a cell past what
    a file their size could need, and a sheet whose end tags do not
    match."""
    many = (1 << 20) + 1000
    sheet = "xl/worksheets/sheet1.xml"

    def births_sheet():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Births"
        for row in [["year", "births"], [2021, 120], [2022, 98]]:
            ws.append(row)
        return wb

    def sheet_data(body):
        def change(name, data):
            if name == sheet:
                data = re.sub(rb"<sheetData>.*</sheetData>", body, data, flags=re.S)
            return data
        return change

    # The custom format's id is the largest; one more would be 0, General.
    wb = births_sheet()
    wb["Births"]["B2"].number_format = "0.000"

    def top_format(name, data):
        if name == "xl/styles.xml":
            assert b'numFmtId="164"' in data
            data = data.replace(b'numFmtId="164"', b'numFmtId="4294967295"')
        return data

    save(wb, os.path.join(FIXTURES, "top-format-id.xlsx"), top_format)

    wb = births_sheet()
    wb.create_sheet("Deaths")

    def top_sheet(name, data):
        if name == "xl/workbook.xml":
            assert b'sheetId="2"' in data
            data = data.replace(b'sheetId="2"', b'sheetId="4294967295"', 1)
        return data

    save(wb, os.path.join(FIXTURES, "top-sheet-id.xlsx"), top_sheet)

    wb = births_sheet()
    chart = BarChart()
    chart.add_data(Reference(wb["Births"], min_col=2, min_row=1, max_row=3), titles_from_data=True)
    wb["Births"].add_chart(chart, "D2")

    def formulas(name, data):
        if name == "xl/charts/chart1.xml":
            close = re.search(rb"</(\w+:)?chartSpace>", data)
            f = b"<c:f>Births!$B$2:$B$3</c:f>"
            data = data[:close.start()] + f * many + data[close.start():]
        return data

    save(wb, os.path.join(FIXTURES, "many-chart-formulas.xlsx"), formulas)

    # Two charts, each under the allowance alone and over it together.
    wb = births_sheet()
    for at in ["D2", "D20"]:
        chart = BarChart()
        chart.add_data(Reference(wb["Births"], min_col=2, min_row=1, max_row=3), titles_from_data=True)
        wb["Births"].add_chart(chart, at)

    def split_formulas(name, data):
        if name in ("xl/charts/chart1.xml", "xl/charts/chart2.xml"):
            close = re.search(rb"</(\w+:)?chartSpace>", data)
            f = b"<c:f>Births!$B$2:$B$3</c:f>"
            data = data[:close.start()] + f * (many // 2 + 1000) + data[close.start():]
        return data

    save(wb, os.path.join(FIXTURES, "split-chart-formulas.xlsx"), split_formulas)

    # A hundred thousand formulas, each inside the one before: each would
    # look for its end past the rest and copy the text they all hold.
    wb = births_sheet()
    chart = BarChart()
    chart.add_data(Reference(wb["Births"], min_col=2, min_row=1, max_row=3), titles_from_data=True)
    wb["Births"].add_chart(chart, "D2")

    def nested(name, data):
        if name == "xl/charts/chart1.xml":
            close = re.search(rb"</(\w+:)?chartSpace>", data)
            f = b"<c:f>" * 100000 + b"Births!$B$2:$B$3" + b"</c:f>" * 100000
            data = data[:close.start()] + f + data[close.start():]
        return data

    save(wb, os.path.join(FIXTURES, "nested-chart-formula.xlsx"), nested)

    # Cells without references, each after the one before: a few
    # kilobytes give more than a million.
    row = b"<row>" + b"<c><v>1</v></c>" * 1024 + b"</row>"

    save(births_sheet(), os.path.join(FIXTURES, "many-cells.xlsx"),
         sheet_data(b"<sheetData>" + row * 1100 + b"</sheetData>"))

    # Two sheets that each give one cell over and over: each is under the
    # allowance alone, and over it together, though they fill one place.
    again = (b'<sheetData><row r="1">' + b'<c r="A1"><v>1</v></c>' * (many // 2 + 1000)
             + b"</row></sheetData>")
    wb = births_sheet()
    wb.create_sheet("Deaths")["A1"] = 1

    def repeated(name, data):
        if name in (sheet, "xl/worksheets/sheet2.xml"):
            data = re.sub(rb"<sheetData>.*</sheetData>", again, data, flags=re.S)
        return data

    save(wb, os.path.join(FIXTURES, "repeated-cells.xlsx"), repeated)

    # calamine ignores end tags' names, so it reads B2 as running on into
    # the cells after it; the edit would write where the reader does not
    # look.
    def text(ref, value, end=b"</t>"):
        return b'<c r="' + ref + b'" t="inlineStr"><is><t>' + value + end + b"</is></c>"

    mismatched = sheet_data(
        b'<sheetData><row r="1">' + text(b"A1", b"year") + text(b"B1", b"region") + text(b"C1", b"births")
        + b'</row><row r="2"><c r="A2"><v>2021</v></c>' + text(b"B2", b"North", b"</definedName>")
        + b'<c r="C2"><v>120</v></c></row><row r="3"><c r="A3"><v>2022</v></c>' + text(b"B3", b"South")
        + b'<c r="C3"><v>98</v></c></row></sheetData>')
    save(births_sheet(), os.path.join(FIXTURES, "mismatched-end.xlsx"), mismatched)


def long_formats():
    """A small workbook whose first cell format shows numbers with a
    number format millions of characters long, which an edit writing
    dates used to read again for every cell."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Births"
    for row in [["year", "births"], [2021, 120], [2022, 98]]:
        ws.append(row)
    ws["B2"].number_format = "0.000"

    def long_code(name, data):
        if name == "xl/styles.xml":
            assert b'formatCode="0.000"' in data
            data = data.replace(b'formatCode="0.000"', b'formatCode="' + b"0" * 5_000_000 + b'"')
            xfs = re.search(rb"<cellXfs[^>]*>\s*<xf ", data)
            first = data.index(b'numFmtId="0"', xfs.end())
            data = data[:first] + b'numFmtId="164"' + data[first + len(b'numFmtId="0"'):]
        return data

    save(wb, os.path.join(FIXTURES, "long-format.xlsx"), long_code)


def sheet_choices():
    """Workbooks where an edit used to pick the wrong sheet or table
    column, miss a table, or add a sheet in the wrong dialect: sheets
    named apart only by a letter R lowers like another, a table column
    whose extension holds another tableColumn, a sheet that names its
    table through a nearer namespace declaration, and a Strict workbook."""
    rels = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    def births_book():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Births"
        for row in [["year", "births"], [2021, 120], [2022, 98]]:
            ws.append(row)
        ws.add_table(Table(displayName="BirthsTable", ref="A1:B3"))
        return wb

    # R lowers "\u0130" to "i".
    wb = openpyxl.Workbook()
    wb.active.title = "\u0130"
    wb.active["A1"] = 41
    wb.create_sheet("i")["A1"] = 42
    save(wb, os.path.join(FIXTURES, "dotted-i.xlsx"))

    def column_ext(name, data):
        if name == "xl/tables/table1.xml":
            old = b'<tableColumn id="1" name="year" />'
            assert old in data
            data = data.replace(old, b'<tableColumn id="1" name="year"><extLst><ext uri="urn:registry">'
                                b'<reg:tableColumn xmlns:reg="urn:registry" units="persons"/>'
                                b"</ext></extLst></tableColumn>")
        return data

    save(births_book(), os.path.join(FIXTURES, "table-column-ext.xlsx"), column_ext)

    def nearer_prefix(name, data):
        if name == "xl/worksheets/sheet1.xml":
            old = b'<tableParts count="1"><tablePart xmlns:r="' + rels + b'" r:id="rId1" /></tableParts>'
            assert old in data
            data = data.replace(old, b'<tableParts xmlns:r="' + rels + b'" count="1"><tablePart r:id="rId1" /></tableParts>')
            data = data.replace(b"<worksheet ", b'<worksheet xmlns:r="urn:registry" ', 1)
        return data

    save(births_book(), os.path.join(FIXTURES, "table-nearer-prefix.xlsx"), nearer_prefix)

    # Every Transitional namespace in its Strict form.
    def strict(name, data):
        data = data.replace(b"http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                            b"http://purl.oclc.org/ooxml/spreadsheetml/main")
        data = data.replace(rels, b"http://purl.oclc.org/ooxml/officeDocument/relationships")
        if name == "xl/workbook.xml":
            data = data.replace(b"<workbook ", b'<workbook conformance="strict" ', 1)
        return data

    def one_cell():
        wb = openpyxl.Workbook()
        wb.active.title = "Births"
        wb.active["A1"] = 7
        return wb

    save(one_cell(), os.path.join(FIXTURES, "strict.xlsx"), strict)

    # Strict, said only by its namespace, spelled with a character
    # reference longer than xlkit's own decoder reads.
    def strict_escaped(name, data):
        data = strict(name, data)
        if name == "xl/workbook.xml":
            data = data.replace(b'conformance="strict" ', b"", 1)
            data = data.replace(b'xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"',
                                b'xmlns="http://purl.oclc.org/ooxml/spreadsheetml/m&#x' + b"0" * 40 + b'61;in"', 1)
        return data

    save(one_cell(), os.path.join(FIXTURES, "strict-escaped.xlsx"), strict_escaped)

    # Transitional, though its root declares Strict's namespace for a
    # prefix it never uses.
    def strict_prefix(name, data):
        if name == "xl/workbook.xml":
            data = data.replace(b"<workbook ", b'<workbook xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" ', 1)
        return data

    save(one_cell(), os.path.join(FIXTURES, "strict-prefix.xlsx"), strict_prefix)

    # The sheet lists a table whose relationship is not there.
    def lost_table(name, data):
        if name == "xl/worksheets/sheet1.xml":
            assert b'r:id="rId1" /></tableParts>' in data
            data = data.replace(b'r:id="rId1" /></tableParts>', b'r:id="rId9" /></tableParts>')
        return data

    save(births_book(), os.path.join(FIXTURES, "table-lost.xlsx"), lost_table)

    # The table part's root is not a table, though a table is inside it.
    def wrapped_table(name, data):
        if name == "xl/tables/table1.xml":
            data = b"<wrapper>" + data + b"</wrapper>"
        return data

    save(births_book(), os.path.join(FIXTURES, "table-wrapped.xlsx"), wrapped_table)


def main():
    os.makedirs(EXTDATA, exist_ok=True)
    os.makedirs(FIXTURES, exist_ok=True)
    report()
    births()
    messy()
    dates(False)
    dates(True)
    template()
    edge()
    edge1904()
    review()
    features()
    unsafe()
    inherited()
    hostile()
    scoped_names()
    edit_tables()
    edit_encodings()
    element_counts()
    ids_and_repeats()
    long_formats()
    sheet_choices()


if __name__ == "__main__":
    sys.exit(main())
