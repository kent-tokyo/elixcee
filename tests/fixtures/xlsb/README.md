# `.xlsb` fixtures

Excel-written binary workbooks (except `sheetjs_short_cells.xlsb`) from calamine's test suite
(<https://github.com/tafia/calamine/tree/master/tests>, MIT, Copyright (c) 2016
Johann Tuffe; see `THIRD_PARTY_NOTICES.md`). `tests/xlsb_reader.rs` reads each
with elixcee's native reader and with calamine and compares the results.

| File | Covers |
|---|---|
| `any_sheets.xlsb` | visible, hidden and very hidden sheets, a chart sheet |
| `date.xlsb`, `date_1904.xlsb` | date/duration formats, the 1904 date system |
| `issues.xlsb` | all value types, errors, rich and special-character text, formulas |
| `merge_cells.xlsb` | merged ranges |
| `shared_formulas.xlsb` | 1,200 shared formula cells, an array formula, cross-sheet refs |
| `sheetjs_short_cells.xlsb` | written by SheetJS `xlsx` 0.18.5 (`bookType: "xlsb"`), which stores cells as short records (`BrtShort*`, no column) |
