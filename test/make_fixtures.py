"""Builds test workbooks the way Excel would save each person's copy."""
import datetime as dt, json, sys, zipfile, shutil
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

BASE = [
    ["P-100", "Hammer", 10, 12.5, "open", dt.datetime(2026, 1, 5)],
    ["P-101", "Wrench", 4, 8.0, "open", dt.datetime(2026, 1, 9)],
    ["P-102", "Drill", 2, 89.0, "closed", dt.datetime(2026, 2, 1)],
    ["P-103", "Saw", 7, 23.0, "open", dt.datetime(2026, 2, 14)],
    ["P-104", "Level", 5, 15.0, "open", dt.datetime(2026, 3, 2)],
]

def build(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["ID", "Item", "Qty", "Price", "Status", "Date", "Total"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for i, r in enumerate(rows, start=2):
        ws.append(r + [f"=C{i}*D{i}"])
        ws.cell(i, 4).number_format = '$#,##0.00'
        ws.cell(i, 6).number_format = 'yyyy-mm-dd'
    last = len(rows) + 1
    t = last + 2
    ws.cell(t, 1, "Grand total")
    ws.merge_cells(start_row=t, start_column=1, end_row=t, end_column=6)
    ws.cell(t, 7, f"=SUM(G2:G{last})")
    ws.add_table(Table(displayName="OrderTable", ref=f"A1:G{last}"))
    ws.conditional_formatting.add(f"C2:C{last}", CellIsRule(operator="lessThan", formula=["3"], fill=PatternFill("solid", fgColor="FFC7CE")))
    dv = DataValidation(type="list", formula1='"open,closed"')
    ws.add_data_validation(dv)
    dv.add(f"E2:E{last}")
    ws.cell(t, 7).comment = Comment("Checked monthly", "Ana")
    chart = BarChart()
    chart.title = "Quantity"
    chart.add_data(Reference(ws, min_col=3, min_row=1, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=2, min_row=2, max_row=last))
    ws.add_chart(chart, f"A{t + 2}")
    s = wb.create_sheet("Summary")
    s.append(["Revenue", f"=Orders!G{t}"])
    s.append(["Units", f"=SUM(Orders!C2:C{last})"])
    s.append(["First item", "=Orders!B2"])
    wb.defined_names["Quantities"] = DefinedName("Quantities", attr_text=f"Orders!$C$2:$C${last}")
    wb.save(path)

out = sys.argv[1]
import copy
base = copy.deepcopy(BASE)
mine = copy.deepcopy(BASE)
mine[0][2] = 11                      # I changed Hammer qty
mine[2][4] = "open"                  # I reopened Drill
mine[3][3] = 25.0                    # conflict: Saw price
theirs = copy.deepcopy(BASE)
theirs[1][2] = 6                     # they changed Wrench qty
theirs[3][3] = 27.0                  # conflict: Saw price
theirs.insert(2, ["P-105", "Chisel", 3, 11.0, "open", dt.datetime(2026, 3, 20)])  # inserted mid-table
theirs.append(["P-106", "Plane", 1, 40.0, "open", dt.datetime(2026, 4, 1)])       # appended
for name, rows in (("base", base), ("mine", mine), ("theirs", theirs)):
    build(f"{out}/{name}.xlsx", rows)
# A macro workbook: same content plus a stand-in VBA project that must survive untouched.
shutil.copy(f"{out}/mine.xlsx", f"{out}/mine.xlsm")
with zipfile.ZipFile(f"{out}/mine.xlsm", "a") as z:
    z.writestr("xl/vbaProject.bin", b"\xd0\xcf\x11\xe0fake-macro-bytes" * 50)
