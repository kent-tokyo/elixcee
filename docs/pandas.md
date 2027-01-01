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

elixcee 1.11.0 on an Apple M4 (Python 3.13.6, pandas 3.1.2, openpyxl 3.1.5), with a
frame of 10 float columns and one text column. Median of 5 runs, measured on
2027-01-02:

| Rows | elixcee.pandas write | pandas + openpyxl write | elixcee.pandas read | pandas + openpyxl read |
|---:|---:|---:|---:|---:|
| 40,000 | 0.32 s | 1.83 s | 0.15 s | 0.94 s |
| 100,000 | 0.80 s | 4.83 s | 0.38 s | 2.55 s |

Reproduce with `python -I compat/benchmarks/pandas_speed.py`. All samples are in
[the raw results](benchmarks/raw-1.11.0/pandas.json).
