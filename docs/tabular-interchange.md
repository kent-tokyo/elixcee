# Parquet and JSON Lines

The Python APIs convert a rectangular worksheet range to a table and create a
new XLSX workbook from a table. Install Parquet support with
`pip install 'elixcee[parquet]'`. JSON Lines uses the Python standard library.

```python
from elixcee.parquet import xlsx_to_parquet, parquet_to_xlsx

xlsx_to_parquet(
    "sales.xlsx", "sales.parquet", sheet="Sales", cell_range="A1:C100",
    schema={"id": "string", "date": "date", "amount": "float64"},
)
parquet_to_xlsx("sales.parquet", "report.xlsx", columns=["id", "amount"])
```

The range's first row supplies unique, nonempty column names and must match the
schema in order. Supported export types are `string`, `bool`, `int64`,
`float64` and `date`. The remaining rows, including blank rows, become records.
Date columns require whole-day Excel serials and respect the workbook's 1900
or 1904 date system. The nonexistent 1900-02-29 is rejected.
Parquet timestamp imports support timezone-free values with at most millisecond
precision. Values with sub-millisecond precision and timezone-aware timestamp
columns are rejected.
ISO date cells are supported for cached-value exports when the cell contains
a date or a midnight datetime without a timezone. Recalculation of a range
containing ISO date cells is not yet supported.

```python
from elixcee.jsonl import jsonl_to_xlsx, xlsx_to_jsonl

jsonl_to_xlsx("sales.jsonl", "sales.xlsx", columns=["id", "date"],
              date_columns=["date"])
xlsx_to_jsonl("sales.xlsx", "sales.jsonl", sheet="Sheet1",
              cell_range="A1:B100", date_columns=["date"])
```

JSON Lines accepts flat objects, one per line. Dates in designated columns use
ISO dates. Missing fields become blank cells. Unknown or duplicate keys,
nested values, empty input lines and non-finite numbers are rejected with a
line number. Empty strings and blank cells remain distinct.

Exports use stored formula values by default. Pass `recalculate=True` to
recalculate in the workbook VM. Recalculation rejects shared formula followers,
whose formulas the VM cannot reconstruct. Excel errors, missing formula values, ranges
intersecting merged cells, invalid dates and incompatible types cause a
failure. A failed conversion leaves an existing destination untouched.
Each conversion accepts an optional `ReadCancellation` handle. Cancellation
raises `InterruptedError` and leaves an existing destination untouched.
Exports use a row reader when the worksheet has ordered explicit cell and row
references. Other worksheets and recalculation use the workbook VM. Parquet
imports use a bounded streaming writer.
Formatting, VBA, formulas and charts are outside the converted table.

The [XLSX-to-Parquet benchmark](benchmarks/release-1.11.0-2027-01-02.md#xlsx-to-parquet)
records export time and peak memory on 10,000- and 100,000-row sheets and
includes commands to reproduce the measurements.
