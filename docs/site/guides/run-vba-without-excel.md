---
title: How to run Excel VBA macros without Excel (Linux, macOS, Docker, CI)
description: Run a VBA Sub against an xlsm/xlsx file from Python or the command line, with no Microsoft Excel installed, using the open-source elixcee library.
lang: en
---
# How to run Excel VBA macros without Excel

You can run data-processing VBA without Microsoft Excel by using
[elixcee](../index.md), an open-source VBA runtime with a Python API and a CLI.
It works on Linux, macOS and Windows, including containers and CI runners.

## From Python

```bash
pip install elixcee
```

```python
import elixcee

vba = """
Sub AddTotals()
    Dim i As Long, last As Long
    last = Cells(Rows.Count, 1).End(xlUp).Row
    For i = 2 To last
        Cells(i, 3).Value = Cells(i, 1).Value * Cells(i, 2).Value
    Next i
    Cells(last + 1, 3).Formula = "=SUM(C2:C" & last & ")"
End Sub
"""

vm = elixcee.Vm()
vm.set_range("A1:B3", [["qty", "price"], [2, 100], [3, 250]])
vm.run(vba, "AddTotals")
vm.recalculate()
print(vm.get_cell(4, 3))   # 950
vm.save_workbook("totals.xlsx")
```

To work on an existing file, use `vm = elixcee.load_workbook("input.xlsm")`.
The VBA source is passed separately as text: export your modules as `.bas`
files (in the Excel VBA editor, File > Export File) and keep them in version
control. elixcee does not extract and execute the macros stored in the file.

## From the command line

Download the CLI from
[GitHub Releases](https://github.com/kent-tokyo/elixcee/releases), then:

```bash
elixcee Module1.bas AddTotals --file input.xlsx --output result.xlsx
```

`elixcee check Module1.bas` lists unsupported code before anything runs, and
`elixcee report book.xlsm` says whether a whole workbook can run without Excel.

## What works and what does not

Loops, procedures, arrays, `Range`/`Cells`, multiple sheets, `Find`, sorting,
filtering, `Dictionary`, class modules and `WorksheetFunction` run. UserForms,
charts and Pivot objects, other Office applications, file writes and `Shell`
do not. Skipped statements are reported, never silently ignored. The full list
is [VBA at a glance](../FUNCTIONS.md#vba-at-a-glance).

## Other ways

- **Excel itself** (by hand, or driven by xlwings or COM) runs everything, but
  needs a licensed Excel on Windows or macOS.
- **LibreOffice** in headless mode can run many macros through its VBA
  compatibility mode, and needs LibreOffice installed.
- **elixcee** is a small self-contained package for data-processing macros,
  where a strict report of what was not executed matters.
