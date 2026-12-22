# pandas: `read_excel` / `to_excel` without openpyxl

`elixcee.pandas` reads and writes DataFrames with elixcee's own reader and
writer, so pandas needs neither openpyxl nor xlsxwriter installed.

```python
import elixcee.pandas as xp

df = xp.read_excel("input.xlsx", sheet_name="Data")        # like pd.read_excel
xp.to_excel(df, "output.xlsx", sheet_name="Data", index=False)  # like df.to_excel
xp.to_excel({"Q1": q1, "Q2": q2}, "quarters.xlsx")          # several sheets
```

## Migrating

| pandas | elixcee.pandas |
|---|---|
| `pd.read_excel(path, sheet_name=0, header=0, index_col=None, usecols=None, skiprows=0, nrows=None)` | Same arguments. `skiprows` is a count. |
| `pd.read_excel(path, sheet_name=None)` or a list | Returns a dict, as in pandas |
| `df.to_excel(path, sheet_name=..., index=..., header=..., startrow=..., startcol=..., na_rep=..., freeze_panes=(1, 0))` | `xp.to_excel(df, path, ...)` with the same arguments |
| `pd.ExcelWriter` with several `to_excel` calls | `xp.to_excel({"Sheet A": df1, "Sheet B": df2}, path)` |
| Formula cells come back as the value Excel cached, or NaN if none | Same, and `read_excel(path, recalculate=True)` computes them with elixcee's engine |

Dates and datetimes round-trip as `datetime64` when the cell has a date
number format. Missing values (`None`, `NaN`, `NaT`) are written as empty
cells, or as `na_rep` when given. MultiIndex rows and columns are written as
several index columns and header rows.

Not supported yet: `dtype=`, `converters=`, `parse_dates=`, header styling
(pandas makes the header bold), and appending to an existing workbook. For
anything else, load the workbook with `elixcee.load_workbook` and use the `Vm`
methods directly.

## Speed

Measured before 1.1.0 (December 2026) on the development container (Linux, Python 3.13, pandas 3.1.1,
openpyxl 3.1.5) with a frame of 10 float columns and one text column:

| rows | elixcee.pandas write | pandas + openpyxl write | elixcee.pandas read | pandas + openpyxl read |
|---:|---:|---:|---:|---:|
| 40,000 | 0.89 s | 4.63 s | 0.82 s | 1.37 s |
| 100,000 | 2.51 s | 13.27 s | 2.79 s | 6.06 s |

Single runs on a shared machine, so treat them as rough.
