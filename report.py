from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from engine import STATES

NAVY = "123252"
TEAL = "007A70"


def style(cell, bg, ink="FFFFFF", size=11, bold=True):
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=size, bold=bold, color=ink)
    cell.alignment = Alignment(
        vertical="center",
        indent=1,
        horizontal="right" if cell.data_type in ("n", "f") else "left",
    )


def table(sheet, columns, rows, widths):
    sheet.append(columns)
    for col, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    for cell in sheet[1]:
        style(cell, NAVY)
    sheet.row_dimensions[1].height = 28
    for n, row in enumerate(rows, 2):
        sheet.row_dimensions[n].height = 22
        for col, value in enumerate(row, 1):
            c = sheet.cell(n, col, value)
            if isinstance(value, str):
                c.data_type = "s"
            style(c, "EDF6FA" if n % 2 == 0 else "FFFFFF", NAVY, 10, False)
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "C2"


def export(path, result):
    rows, issues = result
    w = Workbook()
    s = w.active
    s.title = "Overview"
    d = w.create_sheet("Inventory")
    q = w.create_sheet("Review")
    table(
        d,
        [
            "SKU",
            "Product",
            "Status",
            "Old price",
            "Price",
            "Price %",
            "Old stock",
            "Stock",
            "Stock +/-",
            "Old pack",
            "Pack",
            "Old unit",
            "Unit cost",
            "Unit %",
            "Old EAN",
            "EAN",
            "Old product",
        ],
        rows,
        [15, 24, 17, 14, 14, 14, 14, 14, 14, 14, 12, 15, 15, 14, 20, 20, 24],
    )
    table(
        q,
        ["Source", "Row", "SKU", "Reason", "Product", "Price", "Stock", "Pack", "EAN"],
        issues,
        [17, 10, 16, 65, 23, 13, 12, 12, 20],
    )
    for n in range(2, len(rows) + 2):
        for letter, formula in {
            "F": 'IF(OR(D@=0,E@=""),"",E@/D@-1)',
            "I": 'IF(COUNT(G@:H@)=2,H@-G@,"")',
            "L": 'IF(J@>0,D@/J@,"")',
            "M": 'IF(K@>0,E@/K@,"")',
            "N": 'IF(OR(L@="",L@=0,M@=""),"",M@/L@-1)',
        }.items():
            if (
                (letter in "FIN" and d[f"C{n}"].value in ("Added", "Removed"))
                or (letter == "M" and d[f"E{n}"].value is None)
                or (letter == "L" and d[f"D{n}"].value is None)
            ):
                continue
            c = d[f"{letter}{n}"]
            c.value = "=" + formula.replace("@", str(n))
            style(c, "E3F5F1", "000000", 10, False)
            c.number_format = (
                "+0.00%;[Red]-0.00%;0.00%"
                if letter in "FN"
                else "0" if letter == "I" else "0.0000"
            )
        for letter in "DE":
            d[f"{letter}{n}"].number_format = "0.00##"
    for col in "ABCDEFGHIJ":
        s.column_dimensions[col].width = 12
    s.column_dimensions["A"].width = 27
    s.column_dimensions["B"].width = 16
    for n in range(1, 18):
        s.row_dimensions[n].height = 24

    def band(n, text, bg, ink="FFFFFF", size=11):
        s.merge_cells(f"A{n}:J{n}")
        s[f"A{n}"] = text
        style(s[f"A{n}"], bg, ink, size)

    band(1, "DataFlow   /   Inventory comparison", NAVY, size=18)
    s.row_dimensions[1].height = 40
    band(
        2,
        "SNAPSHOT REPORT      /      Previous vs current      /      Match key: SKU",
        TEAL,
    )
    for n, title in enumerate(
        ["Classification", *STATES, "Compared SKUs", "Flagged rows"], 4
    ):
        s[f"A{n}"] = title
        s[f"B{n}"] = (
            "Count"
            if n == 4
            else (
                f"=COUNTIF(Inventory!C2:C{max(2,len(rows)+1)},A{n})"
                if n <= 8
                else (
                    "=SUM(B5:B8)"
                    if n == 9
                    else f"=COUNTA(Review!B2:B{max(2,len(issues)+1)})"
                )
            )
        )
        for c in "AB":
            style(
                s[f"{c}{n}"],
                (
                    NAVY
                    if n == 4
                    else "FFEBD8" if n == 10 else "E3F5F1" if n == 9 else "EDF4F9"
                ),
                "FFFFFF" if n == 4 else NAVY,
            )
    chart = BarChart()
    chart.type = "bar"
    chart.legend = None
    chart.width = 14
    chart.height = 7.2
    chart.x_axis.tickLblPos = "low"
    chart.add_data(Reference(s, min_col=2, min_row=5, max_row=8))
    chart.set_categories(Reference(s, min_col=1, min_row=5, max_row=8))
    chart.series[0].graphicalProperties.solidFill = TEAL
    s.add_chart(chart, "D4")
    band(14, "HOW TO READ THIS REPORT", NAVY)
    for i, t in enumerate(
        [
            "Inventory   /   Price is per pack. Unit cost = price divided by pack size. Stock is counted in packs.",
            "Review   /   Flagged rows are excluded on both sides by SKU. Fix the source files and rerun.",
            "Blank changes indicate missing comparisons or a zero starting price. Use the same currency in both files.",
        ],
        15,
    ):
        band(i, t, "EDF4F9", NAVY, 10)
    for sh in w:
        sh.sheet_view.showGridLines = False
        sh.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        sh.page_setup.orientation = "landscape"
        sh.page_setup.paperSize = sh.PAPERSIZE_A3 if sh == d else sh.PAPERSIZE_A4
        sh.page_setup.fitToWidth = 1
        sh.page_setup.fitToHeight = 0
        sh.print_title_rows = "1:1"
        sh.sheet_properties.tabColor = TEAL if sh != q else "DA853D"
    w.save(path)
