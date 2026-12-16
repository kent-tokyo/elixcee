"""Regenerates three_d.xlsx: 3D references whose tab order differs from name order.

Run with openpyxl 3.1.5: python3 make_three_d.py
Tabs are Jan, Feb, Mar, Jun, Total. Alphabetically Jan:Mar would be
Jan, Jun, Mar (sum 8); in tab order it is Jan, Feb, Mar (sum 6).
"""
import os
from openpyxl import Workbook

wb = Workbook()
wb.remove(wb.active)
for i, name in enumerate(["Jan", "Feb", "Mar", "Jun"], start=1):
    ws = wb.create_sheet(name)
    ws["A1"] = i
    ws["A2"] = i * 10
total = wb.create_sheet("Total")
total["A1"] = "=SUM(Jan:Mar!A1)"
total["A2"] = "=SUM(Jan:Mar!A1:A2)"
total["A3"] = "=SUM(Mar:Jan!A1)"
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "three_d.xlsx")
wb.save(out)
