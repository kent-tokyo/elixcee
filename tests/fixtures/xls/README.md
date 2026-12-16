# `.xls` fixtures

`tests/xls_reader.rs` reads each with elixcee's native reader and with calamine
and compares the results.

| File | Source | Covers |
|---|---|---|
| `any_sheets.xls`, `date.xls`, `date_1904.xls`, `issues.xls`, `merge_cells.xls`, `xls_wrong_decimals.xls` | calamine's test suite (<https://github.com/tafia/calamine/tree/master/tests>, MIT, Copyright (c) 2016 Johann Tuffe; see `THIRD_PARTY_NOTICES.md`), written by Excel | sheet states, date formats and the 1904 system, all value types, merges, RK numbers |
| `biff5_write.xls` | calamine's test suite, written by SheetJS | Excel 5.0/95 (BIFF5) |
| `biff5_formula_ptg_ref.xls` | calamine's test suite | an Excel 5.0/95 formula |
| `as3xls_BIFF5.xls` | ExcelDataReader's test data (<https://github.com/ExcelDataReader/ExcelDataReader>, MIT, Copyright (c) 2014-2026 ExcelDataReader contributors; see `THIRD_PARTY_NOTICES.md`) | Excel 5.0/95 formulas |
| `formula_sheet_names.xls` | calamine's test suite | sheet names that must be quoted in formulas |
| `rich.xls`, `d1904.xls` | generated here: openpyxl workbook converted by LibreOffice | formulas (cross-sheet, 3D, names, shared, array, newer functions), Japanese text, number formats, hidden sheets, 1904 |
| `xlwt.xls` | generated here with xlwt | another writer's record layout |
