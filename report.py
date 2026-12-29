"""Excel layout and formulas for the 2026 fictional sales report."""
from datetime import date

from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from generate import HEADERS, REGIONS

NAVY, TEAL, PALE = "15304A", "08796F", "E5F4F1"
MONEY = '#,##0.00;[Red](#,##0.00);"-"'


def layout(sheet, widths, color):
    sheet.sheet_properties.tabColor = color
    sheet.sheet_view.showGridLines = False
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width


def band(sheet, row, background, size=11):
    sheet.row_dimensions[row].height = size + 14
    for cell in sheet[row]:
        cell.fill = PatternFill("solid", fgColor=background)
        cell.font = Font(name="Calibri", bold=True, size=size, color="FFFFFF")
        cell.alignment = Alignment(vertical="center", indent=1)


def text_cell(cell, value):
    # Audit text must stay literal, even when the source contains a formula.
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def write_clean(sheet, accepted):
    sheet.title = "Clean"
    layout(sheet, (18, 18, 26, 15, 14, 16, 18, 16), TEAL)
    sheet.freeze_panes = "A2"
    sheet.append([*HEADERS, "Revenue", "Source row"])
    band(sheet, 1, NAVY)
    for n, (key, day, customer, region, qty, price, source) in enumerate(accepted, 2):
        sheet.append([key, day, customer, region, qty, price, f"=ROUND(E{n}*F{n},2)", source])
        text_cell(sheet[f"A{n}"], key)
        sheet[f"B{n}"].number_format = "yyyy-mm-dd"
        for column in "FG":
            sheet[f"{column}{n}"].number_format = MONEY
    table = Table(displayName="Sales", ref=f"A1:H{max(2, sheet.max_row)}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)


def write_summary(sheet, counts):
    layout(sheet, (19, 18, 18, 18, 18, 20), NAVY)
    sheet.freeze_panes = "B6"
    sheet.merge_cells("A1:F1")
    sheet["A1"] = "Sales revenue   /   2026"
    band(sheet, 1, NAVY, 17)
    sheet.merge_cells("A2:F2")
    sheet["A2"] = "FICTIONAL DATA     •     USD     •     Only accepted orders contribute to revenue"
    sheet["A2"].font = Font(color=TEAL, bold=True)
    sheet.row_dimensions[2].height = 24
    sheet.merge_cells("A3:F3")
    sheet["A3"] = (f"Import snapshot     |     {counts.total} rows     •     {counts.clean} accepted"
                   f"     •     {counts.duplicates} duplicates     •     {counts.rejected} rejected")
    sheet["A3"].font = Font(color=NAVY)
    sheet.append([])  # row 4
    sheet.append(["Month", *REGIONS, "Total USD"])
    band(sheet, 5, TEAL)
    for month in range(1, 13):
        row = month + 5
        sheet.cell(row, 1, date(2026, month, 1)).number_format = "[$-409]mmm yyyy"
        for col in "BCDE":
            sheet[f"{col}{row}"] = (
                f'=SUMIFS(Sales[Revenue],Sales[Region],{col}$5,'
                f'Sales[Order date],">="&$A{row},'
                f'Sales[Order date],"<"&DATE(YEAR($A{row}),MONTH($A{row})+1,1))'
            )
        sheet[f"F{row}"] = f"=SUM(B{row}:E{row})"
        sheet.row_dimensions[row].height = 19
        for cell in sheet[row]:
            if cell.column == 6 or month % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=PALE if cell.column == 6 else "F2F6FA")
            if cell.column == 6:
                cell.font = Font(bold=True, color=TEAL)
    sheet.append(["Full year", *(f"=SUM({col}6:{col}17)" for col in "BCDEF")])
    band(sheet, 18, NAVY)
    for row in sheet.iter_rows(min_row=5, max_row=18, max_col=6):
        for cell in row:
            side = "left" if cell.column == 1 else "right"
            cell.alignment = Alignment(horizontal=side, vertical="center", indent=1)
    for row in sheet.iter_rows(min_row=6, max_row=18, min_col=2, max_col=6):
        for cell in row:
            cell.number_format = MONEY

    chart = BarChart()
    chart.type = "col"
    chart.title = "Monthly revenue (USD)"
    chart.legend = None
    chart.width, chart.height = 20, 8
    chart.add_data(Reference(sheet, min_col=6, min_row=5, max_row=17), titles_from_data=True)
    chart.set_categories(Reference(sheet, min_col=1, min_row=6, max_row=17))
    chart.x_axis.numFmt = "[$-409]mmm"
    chart.y_axis.numFmt = "#,##0"
    chart.series[0].graphicalProperties.solidFill = TEAL
    chart.series[0].graphicalProperties.line.noFill = True
    # openpyxl marks axes as deleted in some viewers unless this is explicit.
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.title.overlay = False
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D9E1E8"))
    sheet.add_chart(chart, "A20")

    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = sheet.page_setup.fitToHeight = 1
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sheet.print_options.horizontalCentered = True


def write_issues(sheet, issues):
    layout(sheet, (16, 15, 18, 34, 26, 57), "BF6037")
    sheet.freeze_panes = "C2"
    sheet.append(["Source row", "Status", "Field", "Original value", "New value", "Reason"])
    band(sheet, 1, NAVY)
    colors = {"Changed": TEAL, "Rejected": "B13A27", "Duplicate": "915407"}
    for n, (source, status, field, old, new, reason) in enumerate(issues, 2):
        sheet.append([source, status, field, None, None, reason])
        text_cell(sheet[f"D{n}"], "(blank)" if old is None else old)
        text_cell(sheet[f"E{n}"], "(excluded)" if new is None else new)
        sheet[f"B{n}"].font = Font(color=colors[status], bold=True)
        if n % 2 == 0:
            for cell in sheet[n]:
                cell.fill = PatternFill("solid", fgColor="F2F6FA")
    sheet.auto_filter.ref = sheet.dimensions


def build_report(book, accepted, issues, counts):
    book.properties.title = "Fictional sales • 2026 cleaning report"
    write_clean(book.active, accepted)
    write_summary(book.create_sheet("Summary"), counts)
    write_issues(book.create_sheet("Issues"), issues)
    book.active = 1
    book.calculation.calcMode = "auto"
    book.calculation.fullCalcOnLoad = True
