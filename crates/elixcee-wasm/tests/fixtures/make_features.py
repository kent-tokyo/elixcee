"""Regenerates features.xlsx, the fixture behind elixcee-wasm's native unit tests.

Run with openpyxl 3.1.5: python3 make_features.py
It packs most of what the bridge projects into JSON into one small workbook:
tables, structured references, defined names, autofilters, comments, conditional
formats, data validations, a chart, freeze panes, merges, styles and hidden rows.
"""
import os
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.chart import LineChart
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import (
    AutoFilter, CustomFilter, CustomFilters, FilterColumn, Filters, Top10,
)
from openpyxl.worksheet.table import Table, TableStyleInfo

wb = Workbook()
ws = wb.active
ws.title = "Data"
ws.append(["Item", "Qty", "Price", "Total"])
rows = [("Apple", 3, 1.5), ("Pear", 5, 2.25), ("Plum", 0, 4)]
for i, (name, qty, price) in enumerate(rows, start=2):
    ws.append([name, qty, price])
    ws[f"D{i}"] = "=Sales[@Qty]*Sales[@Price]"
table = Table(displayName="Sales", ref="A1:D4")
table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
table.autoFilter = AutoFilter(ref="A1:D4")
table.autoFilter.filterColumn.append(
    FilterColumn(colId=0, filters=Filters(filter=["Apple", "Pear"]))
)
ws.add_table(table)
ws["F1"] = "=SUM(Sales[Total])"
ws["F2"] = "=COUNTA(Sales[#Headers])"
ws["F3"] = "=ROWS(Sales[#All])"
ws["F4"] = "=ROWS(Sales[#Data])"
ws["F5"] = "=SUM(Sales[[#Data],[Qty]])"
ws["F6"] = "=Rate*2"
ws["F7"] = "=LocalRate+1"
ws["F8"] = "=SEQUENCE(2,2)"
ws["F11"] = "=1/0"
ws["F12"] = True
ws["F13"] = "=Other!A1+1"
ws["F14"] = "=SEQUENCE(1,3)"
ws["G14"] = "blocker"
ws["H1"] = 0.25
ws["H1"].number_format = "0.0%"
ws["H2"] = 44927
ws["H2"].number_format = "yyyy-mm-dd"
ws["H3"] = "styled"
ws["H3"].font = Font(bold=True, italic=True, underline="single", color="FF0000", size=14, name="Arial")
ws["H3"].fill = PatternFill("solid", fgColor="FFFF00")
ws["H3"].alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
thin = Side(style="thin", color="000000")
ws["H3"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
ws.merge_cells("J1:K2")
ws["J1"] = "merged"
ws.row_dimensions[20].hidden = True
ws.column_dimensions["M"].hidden = True
ws.row_dimensions[2].height = 30
ws.column_dimensions["A"].width = 18
ws.freeze_panes = "B2"
ws["A1"].comment = Comment("header note", "tester")
ws.conditional_formatting.add(
    "B2:B4", CellIsRule(operator="greaterThan", formula=["2"], fill=PatternFill("solid", fgColor="00FF00"))
)
ws.conditional_formatting.add(
    "C2:C4", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="FF0000")
)
dv = DataValidation(type="list", formula1='"a,b,c"', allow_blank=True)
dv.add("N1:N5")
ws.add_data_validation(dv)
dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="10")
dv2.add("O1")
ws.add_data_validation(dv2)
chart = BarChart()
chart.title = "Qty"
chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
ws.add_chart(chart, "P2")

other = wb.create_sheet("Other")
other["A1"] = 41
other["B1"] = "=SUM(Sales[Qty])"
other["B2"] = "=Sales[@Qty]"
other["C1"] = "=C2"
other["C2"] = "=C1"
other.auto_filter.ref = "E1:H5"
for col, val in enumerate(["k", "v", "w", "x"]):
    other.cell(row=1, column=5 + col, value=val)
for r in range(2, 6):
    for c in range(5, 9):
        other.cell(row=r, column=c, value=r * c)
other.auto_filter.filterColumn.append(FilterColumn(colId=0, filters=Filters(blank=True)))
other.auto_filter.filterColumn.append(
    FilterColumn(colId=1, customFilters=CustomFilters(_and=True, customFilter=[
        CustomFilter(operator="greaterThan", val="5"),
        CustomFilter(operator="lessThan", val="30"),
    ]))
)
other.auto_filter.filterColumn.append(FilterColumn(colId=2, top10=Top10(top=False, percent=True, val=10)))
other.auto_filter.filterColumn.append(
    FilterColumn(colId=3, customFilters=CustomFilters(customFilter=[CustomFilter(operator="equal", val="x*")]))
)
# A second table whose own filter uses blank, custom and top-10 criteria.
for r, row in enumerate([("Name", "A", "B", "C"), ("n1", 1, 2, 3), ("n2", 4, 5, 6), ("n3", 7, 8, 9)], start=10):
    for c, value in enumerate(row, start=1):
        other.cell(row=r, column=c, value=value)
grid = Table(displayName="Grid", ref="A10:D13")
grid.autoFilter = AutoFilter(ref="A10:D13")
grid.autoFilter.filterColumn.append(FilterColumn(colId=0, filters=Filters(blank=True)))
grid.autoFilter.filterColumn.append(
    FilterColumn(colId=1, customFilters=CustomFilters(_and=True, customFilter=[
        CustomFilter(operator="greaterThanOrEqual", val="2"),
        CustomFilter(operator="lessThan", val="7"),
    ]))
)
grid.autoFilter.filterColumn.append(FilterColumn(colId=2, top10=Top10(top=True, percent=False, val=2)))
grid.autoFilter.filterColumn.append(
    FilterColumn(colId=3, customFilters=CustomFilters(customFilter=[CustomFilter(operator="notEqual", val="6")]))
)
other.add_table(grid)
other.conditional_formatting.add(
    "B11:B13",
    CellIsRule(operator="between", formula=["2", "5"], stopIfTrue=True,
               font=Font(bold=True, italic=True, underline="single", color="0000FF"),
               fill=PatternFill("solid", fgColor="DDDDDD")),
)
other.conditional_formatting.add(
    "C11:C13", FormulaRule(formula=["C11>4"], font=Font(color="FF0000"))
)
line = LineChart()
line.title = "Grid"
line.x_axis.title = "Row"
line.y_axis.title = "Value"
line.add_data(Reference(other, min_col=2, max_col=4, min_row=10, max_row=13), titles_from_data=True)
line.set_categories(Reference(other, min_col=1, min_row=11, max_row=13))
for series, color in zip(line.series, ["FF0000", "00FF00", "0000FF"]):
    series.graphicalProperties.line.solidFill = color
other.add_chart(line, "J10")

hidden = wb.create_sheet("Hidden")
hidden.sheet_state = "hidden"
hidden["A1"] = "secret"

wb.defined_names["Rate"] = DefinedName("Rate", attr_text="Data!$H$1")
other.defined_names["LocalRate"] = DefinedName("LocalRate", attr_text="Other!$A$1")
ws.defined_names["LocalRate"] = DefinedName("LocalRate", attr_text="'Data'!$H$1")

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "features.xlsx")
wb.save(out)
print(out)
