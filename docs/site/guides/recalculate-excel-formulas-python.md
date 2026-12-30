---
title: Recalculate Excel formulas in Python without Excel
description: openpyxl keeps formulas but does not calculate them. Recalculate xlsx formulas in Python with elixcee, with no Excel or LibreOffice installed.
lang: en
---
# Recalculate Excel formulas in Python without Excel

openpyxl reads and writes formulas but does not calculate them: after you edit
an input, the stored results are stale until Excel opens the file.
[elixcee](../index.md) calculates them in Python, with no Excel installed.

```bash
pip install elixcee
```

```python
import elixcee

vm = elixcee.Vm()
vm.set_range("A1:B3", [["item", "amount"], ["a", 120], ["b", 80]])
vm.set_cell_formula(4, 2, "=SUM(B2:B3)")
vm.recalculate()
print(vm.get_cell(4, 2))   # 200

vm.set_cell(2, 2, 500)     # change an input
vm.recalculate()
print(vm.get_cell(4, 2))   # 580
vm.save_workbook("report.xlsx")
```

For an existing file:

```python
import elixcee

vm = elixcee.load_workbook("report.xlsx")
vm.set_cell(2, 2, 900)
vm.recalculate()
vm.save_workbook("report-updated.xlsx")
```

## Keep the openpyxl style

```python
import elixcee.openpyxl as openpyxl

wb = openpyxl.load_workbook("report.xlsx")
ws = wb.active
ws["B2"] = 1000
wb.calculate()             # not in openpyxl
wb.save("report-updated.xlsx")
```

See the [migration guide](../openpyxl-migration.md).

## Coverage

Arithmetic, lookup, text, logical, date and time, statistical, financial,
reference and dynamic-array functions are supported, but not every Excel
function. See the [function list](../FUNCTIONS.md). To compare elixcee's results
with the values Excel saved in your own file, run
`elixcee report book.xlsx --verify`.
