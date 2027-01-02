# Excel-compatible mode

In a few places elixcee's VBA defaults differ from Excel. Excel-compatible mode
follows Excel there. It is off by default in 1.x and planned as the default in
2.0
([conditions for 2.0.0](v2-release-criteria.md)).

## Turning it on

```python
vm = elixcee.Vm()
vm.set_excel_compat(True)
```

```sh
elixcee macro.bas Main --file book.xlsm --excel-compat
elixcee report book.xlsm --verify --excel-compat
```

In Rust, `Vm::set_excel_compat(true)`.

## What changes

| Macro | Default | Excel-compatible mode |
|---|---|---|
| `Range("A1").Value = "10"` | the cell holds text | the cell holds the number 10, as if typed |
| `Range("B1").Value = "=A1*3"` | the cell holds the text | the formula is entered and calculated |
| `"a" = "A"` without `Option Compare` | `True` (ignores case) | `False` (binary comparison) |
| `TypeName(1)`, `TypeName(CInt(1))` | `Long` | `Integer` |
| `TypeName(d)` after `Dim d As Date` | the number's type | `Date` |
| `Worksheets("Nope").Range("A1").Value = 1` | creates the sheet | error 9 |
| `ActiveSheet.Name` in a new workbook | `sheet1` | `Sheet1` |
| a `Currency` written to an unformatted cell | stays a plain number | rounded to cents and given a currency format; `.Value` reads `Currency` |
| a variable that was never assigned, without `Option Explicit` | error | `Empty` |

## Checking a macro before you switch

Run it both ways and compare the results. With a workbook that Excel saved
after running the macro, `report` does the comparison:

```sh
elixcee report book.xlsm --macro Main --expect after.xlsm
elixcee report book.xlsm --macro Main --expect after.xlsm --excel-compat
```

Look for these in the source:

- Text written to cells that must stay text, such as codes with leading zeros.
  Set `NumberFormat = "@"` before writing, which keeps them as text in Excel too.
- String comparisons that expect to ignore case. Add `Option Compare Text`, or
  use `StrComp(a, b, vbTextCompare)`.
- Writes to sheets that the macro does not create.
