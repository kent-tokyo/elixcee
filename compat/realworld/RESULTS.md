# Results

The newest formula comparison is at the end:
[formulas that differ from Excel's saved value](#formulas-that-differ-from-excels-saved-value-2027-01-01).
The file-level run below and its list of gaps are from 2026-12-16; several of
those gaps were fixed in later releases (see the [changelog](../../CHANGELOG.md)).

## Full run, 2026-12-16

Run on 2026-12-16 against branch `claude/project-thread-ym5blt` (on top of 2d2dd48), Linux x86-64, release build with `legacy-formats`.

## File-level results (2974 unique files)

| ext | files | ok | crash | read_error | load_error | recalc_error | save_error | reread_error |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| xls | 649 | 584 | 1 | 61 | 0 | 1 | 0 | 2 |
| xlsb | 120 | 92 | 0 | 27 | 0 | 1 | 0 | 0 |
| xlsm | 30 | 23 | 0 | 7 | 0 | 0 | 0 | 0 |
| xlsx | 2174 | 2050 | 1 | 117 | 1 | 3 | 0 | 2 |
| xltx | 1 | 0 | 0 | 1 | 0 | 0 | 0 | 0 |

## Save → reopen

- saved: 2758
- value/formula changed after reload: 8
- new `elixcee validate` errors (not in the source): 8
- openpyxl cannot open the saved copy (but opens the source): 75

## Recalculation vs Excel's cached values

- files saved by Excel with formulas: 487
- formula cells: 136876, same value: 115118 (84.1%)
- files with every formula matching: 362
- functions in mismatching formulas (files): (no function) 50, SUM 24, IF 19, USER 12, TODAY 10, VLOOKUP 10, SUBTOTAL 8, AND 6, AVERAGE 6, MONTH 6, COUNTIF 6, CONCATENATE 6, INDIRECT 6, ROUND 5, MAX 5

## Files with Japanese/Chinese/Korean text

- 102 files, 101 opened, 1221042 cells

## VBA projects (`elixcee check`)

- projects with code: 45, clean: 33, with errors: 12, extract failures: 27
- source lines: 18528
  - 8 × expected newline, got Dot
  - 4 × Application.visible is not supported in an expression
  - 2 × expected Eq, got Ident("reference")
  - 2 × expected 'end', got Eof
  - 1 × expected Eq, got Newline
  - 1 × 'Set xmldoc = createobject ...' targets an unmodeled object expression and was s
  - 1 × Application.getopenfilename is not supported in an expression
  - 1 × Unknown VBA function: 'msgbox'
  - 1 × duplicate Function 'masknum' across modules 'getprodnum', 'getloyprognum', 'getp
  - 1 × duplicate Function 'getsin' across modules 'getprodnum', 'getloyprognum', 'getpn
  - 1 × duplicate Function 'mod11invt' across modules 'getprodnum', 'getloyprognum', 'ge
  - 1 × duplicate Function 'charlen' across modules 'getprodnum', 'getloyprognum', 'getp
  - 1 × duplicate Function 'trimzeros' across modules 'getprodnum', 'getloyprognum', 'ge
  - 1 × duplicate Function 'mod11dep' across modules 'getprodnum', 'getloyprognum', 'get
  - 1 × duplicate Function 'mod10' across modules 'getprodnum', 'getloyprognum', 'getpnc

## Before the fixes in this branch

On the same corpus without them: 320 `.xlsx` files failed to read (203 of
them because of a UTF-8 byte order mark), and 127 saved copies could not
be opened by openpyxl and 43 failed `validate` (both counted then without
excluding problems the source already had). Formula cells in
Excel-saved files matched Excel's cached values 65% of the time
(84% now; most of the rest is in `.xls` files, see below). Japanese VBA
procedure names did not parse.

## What is left

Expected refusals (no change needed): 42 encrypted workbooks, deliberately
corrupt test files (bad ZIP headers, missing `workbook.xml`, DTDs), and
BIFF2–BIFF5 `.xls`.

Real gaps, largest first:

- ~~**Workbooks with a chart sheet, dialog sheet or Excel 4 macro sheet do not
  open**~~ ("worksheet relationship is missing for Chart1"): about 40 files.
  Fixed: those sheets are skipped when reading and kept on save.
- **Defined names in `.xls` files are not loaded**, so formulas that use
  them are `#NAME?`; this is most of the `.xls` recalculation gap (82% of
  cells match, against 97.6% for Excel-saved `.xlsx`). Belongs with the
  `.xls` reader work.
- **Statistics functions differ from Excel**: `NORM.DIST`, `NORM.INV`,
  `LOGNORM.DIST` agree to about 7 digits only; `F.DIST(x, d1, d2, FALSE)`,
  `Z.TEST` and `POISSON.DIST(x, mean, FALSE)` (#NUM!) are wrong; `AGGREGATE`
  and `AND` over a range in `functions-excel-2010.xlsx` differ.
- Structured references `Table[[#Totals],[Col]]` and `[#This Row]`, and
  names that refer to tables (`TotalMonthlyExpenses`), give `#VALUE!`/`#NAME?`.
- Saving a **Strict OOXML** workbook writes Transitional parts next to
  Strict ones (`sharedStrings.xml` keeps the Strict namespace), so openpyxl
  reads no strings: 45 of the remaining 75 openpyxl failures. 24 more are
  pivot tables openpyxl cannot parse after the save.
- Worksheet `<extLst>` content (Excel 2010+ conditional formats, data
  validations, sparklines) is dropped on save rather than kept.
- `poc-shared-strings.xlsx` (110 KB: one 1 MB shared string referenced by
  every cell) uses several GB of memory and is killed: each cell gets its own
  copy of the string. No current limit stops it.
- A `.xls` file panics inside calamine (`Issue467_EmptyContinueLeftoverbytes.xls`).
- VBA (`elixcee check` on 45 projects, 18,528 lines): a method call on a
  function result (`FindRow(x).Offset(1, 0)`, `Names("x").RefersToRange.Row`),
  `Application.Goto Reference:=`, `Application.Visible`/`Version`/
  `OperatingSystem`, `If MsgBox(...) = vbYes`, the `End` statement, and two
  public procedures with the same name in different modules (valid VBA) are
  reported as errors.

<!-- formulas:begin (generated by formulas.py; do not edit) -->
## Formulas that differ from Excel's saved value (2027-01-02)

`report --verify` over the 2,912 public files: 123,228 formulas compared, 506 differ (99.59% match); 11,161 not compared (5,262 follow `TODAY`, `NOW` or `RAND`; 5,899 are in files that did not finish recalculating). 165 files gave no result. Measured at commit `1558db1`.

| differing cells that | count |
|---|---:|
| follow another differing cell | 111 |
| call a function or name elixcee does not have | 160 |
| hold a saved value that was never recalculated | 62 |
| are unexplained | 173 |

Since `294104f` (614 differing, 247 unexplained): 108 cells now match and 0 differ that did not.
<!-- formulas:end -->

Causes seen among the unexplained cells, not yet fixed:

- `TEXT` with rare number, date and fraction formats;
- `MATCH` with wildcards in the approximate modes;
- `FIXED` and `TEXT` in files saved with a decimal-comma locale, which the file
  does not record;
- `DGET` with computed criteria, and `SUBTOTAL` over nested subtotals;
- `CUBEMEMBER`, which needs the data model, and near-zero `NPV` results.
