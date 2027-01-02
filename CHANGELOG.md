# Changelog

All notable changes to this project are documented in this file, following the [Keep a Changelog](https://keepachangelog.com/en/1.0.0/) format.

## [Unreleased]

## [1.12.0] - 2027-01-02

### Added
- `elixcee::reader::WorkbookReader`: read `.xls`, `.xlsb`, `.ods` and every other supported format from memory or from a path of any name (non-UTF-8 names too), judged by content, with the workbook's `date1904` flag. `xls_code_page` overrides the code page of Excel 5.0/95 `.xls` files (#331).
- `reader::rows::RowReader` and `rows::sheet_names` also read `.xlsb`, one row at a time (#331).
- `diff` reports an inserted or deleted block of rows or columns as one difference (`row_inserted`, `row_deleted`, `column_inserted`, `column_deleted`). `elixcee diff` and `elixcee::analysis::diff_packages` also compare conditional formats, data validation, charts and images of two `.xlsx`/`.xlsm` files, and report package parts that disappeared.
- `elixcee report --expect`: an `output_layout` finding when number formats, merges or hidden rows or columns differ from Excel's copy.
- VBA: `Pmt`, `IPmt`, `PPmt`, `FV`, `PV`, `NPer`, `SLN`, `DDB` and `SYD`, `Enum` members, and `"&H10"` and `"&O17"` as numbers.
- A guide to Excel-compatible mode: `docs/excel-compat.md`.

### Changed
- **Behavior:** `CELL` with an unknown info type returns `#VALUE!` instead of `0`.
- **Behavior:** `report --expect` gives `review` instead of `verified` when the layout differs from Excel's copy.
- `report --verify` labels a bare reference to a constant that differs from the saved value as `stale` (still counted as a mismatch) and prints match and coverage rates.
- `elixcee` no longer depends on `libc` directly, and CI rejects dependencies that build or link C/C++ libraries.
- **License:** `elixcee-wasm` is now `MIT AND Apache-2.0`, because its number formatter is a port of SheetJS's `ssf`. The other crates and the Python package stay MIT.
- `elixcee-wasm` writes workbooks and formats numbers: `writeWorkbook`, `readFormattedWorkbook`, `ssfFormat`, `ssfIsDate`, `ssfParseDateCode` and `ssfTable`.
- `elixcee-vba` is 0.5.0, `elixcee-mcp` is 0.1.16 and `elixcee-wasm` is 0.1.24; `elixcee-types` stays at 0.7.0. `@elixcee/xlsx` 0.2.0 is released alongside.

### Fixed
- `read_typed_values` returned dates 1462 days early for `.xls` and `.xlsb` workbooks in the 1904 date system, and `SheetValues::date1904()` was `false` for them (#329).
- `.xlsb` files saved by Excel 2007 Beta 2 failed with `malformed BrtBundleSh record` (#330).
- Inserting or deleting rows or columns moves the conditional formats that were already in the file; their ranges used to stay where they were.
- Formulas: `ROW`/`COLUMN` of `INDIRECT`, French and German `CELL` info types, `VLOOKUP`/`HLOOKUP`/`MATCH` edge arguments (a fractional index is truncated, errors are returned, blank keys, wildcards), blank and non-blank criteria, `AND`/`OR` with text arguments, `DEVSQ`/`AVEDEV`, `IMREAL`/`COMPLEX`, `UPPER`/`LOWER`/`SUBSTITUTE`/`REPT`, `ADDRESS`, and nested `SUBTOTAL`/`AGGREGATE`.
- Number formats: a single conditional section that does not apply, lower-case exponents, scientific formats with `%` or commas, fractions with literals, and `?` padding in grouped numbers.
- VBA: `c(1)(1)` reads an item of a nested Collection, `Count` works on one, and a `Collection` index past the end is error 9.
- VBA: `For Each r In rng.Rows` and `.Columns` visits whole rows and columns instead of cells, and `Range(a).Copy Range(b)` fills all of `b`.
- VBA: assigning an element of a fixed array of a `Type`, and `Format` with `@` placeholders, which pads from the right.
- Excel-compatible mode: a cell formatted as Text keeps the assigned string, `"1-30"` and `"Jan 31, 2027"` become dates, text that is not a date cannot be assigned to a `Date`, `Single` keeps its precision, numbers read from cells are `Double`, and `TypeName` of literals, conversions and `As Date` variables matches Excel.

## [@elixcee/xlsx 0.2.0] - 2027-01-02

### Changed
- Writing `.xlsx`/`.xlsm` files, compressing them and formatting numbers now run in Rust/WASM, and the package has no npm dependencies (`ssf` is gone). The documented API is unchanged; `SSF`'s undocumented underscore helpers (except `_table`) and `init_table` are removed.
- **License:** now `MIT AND Apache-2.0`, because the number formatter is a port of SheetJS's `ssf`.
- Browser output is compressed, as Node output already was.
- The bundled engine is `elixcee` 1.12.0.

### Fixed
- Files with several column widths, conditional formats, data validations or custom fills are written with valid XML and in schema order.
- A cell with an invalid number format reads without `w` instead of making `read()` throw.
- `write()` works in an esbuild ESM bundle with the package inlined.

## [1.11.0] - 2027-01-01

### Added
- `elixcee::analysis::{suggest, formula_context}`, Python `Vm.suggest_formula()` and `Vm.formula_context()`, and the `elixcee-mcp` `suggest_formula` tool: formulas that continue the pattern around a cell, and a compact view of its surroundings within a character limit.
- `elixcee-mcp`: `inspect_workbook`, `trace_cell`, `audit_workbook`, `edit_structure` (row and column insert or delete with a preview; refuses edits that would change what formulas mean unless `allow_warnings`) and `verify_workbook` tools, and `elixcee::analysis::{inspect, trace}`.
- `elixcee diff <before> <after> [--json]`, `elixcee::analysis::diff` and Python `Vm.diff()`: values, formulas, types, number formats, styles, sheets, names, merges, tables and hidden rows or columns, each reported separately. A formula changed without changing its result is listed.
- `elixcee-mcp`: `create_checkpoint`, `rollback`, `fork_workbook` and `diff_workbook` tools; `write_range` returns `changes` and `run_vba` returns `diff`, which include formula and format changes that `changed_cells` leaves out.
- `elixcee audit <workbook> [--json]`, `elixcee::analysis::audit` and Python `Vm.audit()`: report `#REF!` formulas, a formula or typed number that breaks a filled block, gaps in one, and totals that stop next to another number.
- `elixcee::analysis::{analyze_structural_edit, analyze_sort}` and the matching Python methods: before inserting, deleting or sorting, list the formulas and names that would change and warn about rows left outside a range, lost references and formulas that would read other records. The workbook is not changed.
- `elixcee-mcp` editing tools: `manage_sheets`, `format_range`, `set_sheet_layout`, `edit_range` (clear, copy, move, sort), `find_cells` (find and replace), `add_rule` (data validation and conditional formats), `set_table`, `set_name` and `set_note` (comments and hyperlinks). Each applies to a copy of the workbook and keeps it only when the whole call succeeds.
- `elixcee-mcp` can add charts (`add_chart`), insert pictures (`insert_image`) and show the pictures in a workbook (`read_images`), read its VBA source (`read_vba`), and run the macros stored in the file: `run_vba` no longer needs `code`.
- `elixcee-mcp`: `summarize_range` (filter, group and total a table without reading it), `goal_seek`, `read_range` paging (`max_rows`, `next_range`) and `format: "markdown"`, and `--tools` to offer only some tools.
- `elixcee-mcp` on PyPI: run the server with `uvx elixcee-mcp`, without Rust.
- `elixcee-mcp` can create PivotTables (`create_pivot_table`: one row field, several totals) and sparklines (`add_sparklines`) in saved `.xlsx`/`.xlsm` files.
- `elixcee report`: `--expect after.xlsm` compares every cell after the macros with Excel's copy, `--sequence` runs several macros on one copy, and `--excel-compat`. JSON gains `causes`, `output` and `unchecked`.
- VBA: nested records and record arrays (`o.items(2).v(1)`), `Const` names as array bounds in `Type` fields, `Static a As Long, b As Long`, bare `Calculate`, `Filter`, and chained calls such as `Split(s, ",")(1)`.

### Breaking
- Rust API: `report::{VerifyOptions, Verification, Mismatch}` have new fields and are `#[non_exhaustive]`; build options from `Default` and set fields.

### Changed
- **Behavior:** a procedure's local variables start fresh on every run of a macro on the same `Vm`, as in Excel. They used to keep the previous run's values; code that relied on that should use `Static` or module-level variables, which persist as before. `variables` is still readable after a run.
- **Behavior:** `report` says `verified` for a workbook with macros only if `--expect` matches; a macro that only ran leaves the verdict `ready`.
- **Behavior:** a reference to a single cell is treated like a range in `SUM`, `AVERAGE`, `MIN`, `AND` and similar functions: its text and logical values are left out.
- **Behavior:** elements of typed VBA arrays start at their zero value (`0`, `""`, `False`), also after `ReDim` and `Erase`.
- Excel compat mode: formula, date, time and empty text assigned to `.Value`, unassigned variables, and the first sheet's name behave as in Excel, and cells keep the `Currency` type through a currency number format.
- Faster VBA row delete and insert loops, `Range.Copy` of values, `SORT` and `SORTBY`, first recalculation when formulas read large formula ranges, ODS and HTML loading, xlsb saving and dependency snapshots.
- `elixcee-vba` is 0.4.0, `elixcee-mcp` is 0.1.15 and `elixcee-wasm` is 0.1.23; `elixcee-types` stays at 0.7.0.

### Fixed
- A single-line `If` nested in another (`If a Then If b Then x = 1: Exit For`) ran the statements after the colon even when `b` was false.
- VBA `GoTo` inside a loop, `If`, `Select` or `With` block jumps; the rest of the block used to keep running.
- VBA `&H` and `&O` literals and the `&` Long suffix are read, and `Bump (x)` passes a copy to a `ByRef` parameter.
- `INDIRECT` reads `$A$1`-style addresses, so `INDIRECT(ADDRESS(...))` works.
- `SUMSQ` counts typed logical values, `PRODUCT` of no numbers is 0, paired functions (`SUMX2MY2`, `CORREL`, ...) drop a pair if either side is not a number, `OFFSET(a,0,0,,1)` keeps the height of `a`, and `SUBTOTAL` and `AGGREGATE` skip nested subtotals in loaded files.

### Security
- `elixcee-mcp` refuses formulas that reach the network, start programs or read other files (`WEBSERVICE`, `RTD`, DDE, `[Book.xlsx]Sheet1!A1`, ...) unless started with `--allow-external-formulas`.

## [1.10.0] - 2027-01-01

### Added
- `elixcee-mcp` 0.1.12: official MCP Registry publication metadata and manual, validated publication workflow; accept `--root=<dir>` in addition to `--root <dir>` for client compatibility.
- `elixcee-mcp` 0.1.13: an MCP Bundle (`elixcee-mcp.mcpb`) with prebuilt macOS (Apple silicon and Intel), Windows x64 and Linux x64 servers, so MCP clients can install it without Rust; also listed in the MCP Registry. `--read-only=true` and `--read-only=false` are accepted.
- A documentation site on GitHub Pages with guides for common tasks, plus `llms.txt` and a Markdown copy of every page.

### Changed
- **Behavior:** `WorksheetFunction.Transpose` of a 1-D VBA array returns a 2-D array, as in Excel. Code that indexed the result with one subscript (`t(2)`) now needs two (`t(2, 1)`).
- **Behavior:** `WorksheetFunction.MMult`, `MInverse`, `Transpose` and `Munit` (also through `Application.`) return a 1-based array in the shape of the result, 1-D for a single row.
- **Behavior:** `CONCAT` joins the items of arrays and ranges with nothing between them, in formulas and VBA; `WorksheetFunction.Concat` of an array used to put `", "` between them.
- **Behavior:** `WorksheetFunction.SumIf` sizes a `sum_range` smaller than the criteria range from its top-left cell, and raises when a summed cell holds an error, as in Excel.
- Faster row insert and delete loops in VBA, `Range.Clear` and `Range.ClearContents`, worksheet functions on ranges, array formulas, sorting and filtering functions, and `repair`.
- `elixcee-vba` is 0.3.0 and `elixcee-mcp` is 0.1.14.

### Fixed
- `.Sum(a)` and other calls inside `With WorksheetFunction` or `With Application.WorksheetFunction` work.
- A `Type` with a fixed-size array field can be read and written through a variable of that type.
- `c(1).Name` and `c.Item(1).Name` on a `Collection` of class instances work, including assignment through `c(1).Name`.
- Saving a text with `_x` and four hex digits directly before a control character (such as `_x0041` followed by U+0001) wrote it so that it read back as different text.
- After a canceled or timed-out recalculation, sheets it had not finished stayed marked as up to date until the next full run.

## [1.9.0] - 2026-12-29

### Added
- VBA `Event`, `RaiseEvent` and `WithEvents` in class modules, `CallByName`, and `TypeOf ... Is`.
- Host applications (`host` feature): host-typed variables, longer member chains, named arguments, host events (`VbaHost::take_events`, `Vm::raise_host_event`) and projects of several modules (`Vm::run_host_sub_multi`). The new `VbaHost` methods have defaults.
- Opt-in Excel compat mode: `Vm::set_excel_compat`, Python `set_excel_compat`, CLI `--excel-compat`. Cells read assigned text as typed input, comparison is Binary, `TypeName(1)` is `Integer`, and writing to a missing sheet is error 9. It is planned to be the default in 2.0.
- Table totals rows (`ShowTotals`), `ListRow.Range.Value =`, and `Union(...)` as a bare argument.
- `elixcee report --verify` recalculates every formula and compares it with the value saved in the file; `--macro <name>` also runs that macro in memory, without file access. New verdict `verified`: nothing found, every formula matched and, if there are macros, the named ones ran. It does not prove that a macro's results match Excel's.
- `elixcee report --directory <folder>` reports on every workbook under a folder, and `--html <file>` writes a page for non-developers. Each finding now has a `fix` hint. Rust: `report::assess`, `assess_directory`, `to_html`, `fix_hint`.
- `docs/rust-api.md` states the Rust API compatibility policy, and CI checks each pull request with `cargo semver-checks`.

### Changed
- **Behavior:** declared scalar types are enforced on every assignment: values are converted, or raise Overflow, Type mismatch or Invalid use of Null. Unassigned typed variables start at `0`, `""` or `False`.
- **Behavior:** `Format` uses the number-format engine for numeric patterns (`Format(7,"00000")` is now `00007`), and VBA's calendar before 1900-03-01.
- **Behavior:** `Range.End` skips hidden rows.
- `Range.Find` with `LookAt:=xlWhole` over a range searched repeatedly uses an index.
- `SUMPRODUCT` keeps the numbers of ranges that several formulas read.
- `elixcee-vba` is 0.2.0.

### Fixed
- `On Error GoTo` with `Resume` or `Resume Next` inside a loop or block no longer abandons the loop.
- Currency rounding of exact halves matches Excel.
- `ListRow.Range.Value =` through a table variable silently wrote nothing.
- A date typed without its year (`"1/2"+0`, `VALUE("Mar 5")`, `DATEVALUE`) is read as a date in the current year.
- `FORECAST.ETS.SEASONALITY` returns 0 when no season is found.
- `report` no longer skips every formula containing `[`, lists worksheet functions that need an outside service, finds event handlers by procedure kind, and no longer reads words inside strings and comments as `CreateObject`, `Declare` or `SendKeys`.
- Saving keeps the worksheet extension list (x14 data bars, data validations, sparklines) and form controls when the sheet XML uses a namespace prefix, and the drawing of a sheet whose part is named `Sheet1.xml`.

## [1.8.0] - 2026-12-29

### Breaking
- Rust API: the VBA engine now lives in the new `elixcee-vba` crate, and
  `elixcee::vm::Vm` is a wrapper around it with `Deref`. Public types keep their
  old paths, but mutably borrowing two public fields of a `Vm` at once, or
  destructuring it with `let Vm { .. }`, no longer compiles.
- Rust API: `Vm::variables` is a `VariableMap`, hashed with foldhash. Code that
  names the old `HashMap` type, or assigns a plain `HashMap` to the field, needs
  updating. Python and the CLI are unaffected.
- Rust API: the syntax tree types `Stmt`, `Expr`, `Program` and `ClassFieldDef`
  are `#[non_exhaustive]`. Code outside `elixcee-vba` needs a wildcard arm to
  match the enums and can no longer build the two structs with literals.

### Added
- New crate `elixcee-vba` 0.1.0: the VBA lexer, parser, syntax tree and runtime.
  `elixcee` remains the crate to depend on.
- `elixcee report <workbook> [--json]` says whether a workbook can run without
  Excel and lists what stands in the way. In the library:
  `reader::read_vba_modules` and `report::migration_report`.

### Changed
- Faster VBA variable access; loops run about 22% fewer instructions.
- Faster formula lookups, range reads and NETWORKDAYS; faster `validate`,
  `repair`, range styling and saving to text formats, `.ods`, `.xlsb` and styled
  `.xlsx`.
- Large parts of saved `.xlsb` files are compressed at a faster level.
- `elixcee-wasm` 0.1.20 and `elixcee-mcp` 0.1.10 track `elixcee` 1.8.0;
  `elixcee-types` stays at 0.7.0.

### Fixed
- `load_workbook` in Python failed with "unrecognised file content" on a `.dbf`
  file, including one saved by elixcee.

## [1.7.0] - 2026-12-28

### Added
- Read Apple Numbers (`.numbers`) documents: values, dates, durations and
  merged ranges, one worksheet per table.
- Read web archives (`.mht`, `.mhtml`), WPS Office `.et`/`.ett` and Gnumeric
  `.gnumeric` workbooks.
- Read and write `.json`, JSON Lines (`.jsonl`, `.ndjson`) and Markdown tables
  (`.md`, `.markdown`). Output holds cached values.
- Write dBASE `.dbf`, SYLK `.slk`, `.dif` (values of the active sheet) and
  Excel 97-2003 `.xlt` templates.
- `.xls` and `.xlsb` output keeps fonts, solid fills, borders, alignment,
  column widths, row heights, hidden rows and columns, and defined names.
- Open password-protected `.xlsx`/`.xlsm`: `elixcee decrypt` in the release CLI
  binaries, `elixcee.decrypt_workbook` in Python, and `reader::decrypt_workbook`
  behind the Rust `decrypt` feature (off by default for the library). elixcee
  still does not write encrypted files.
- MCP `save_workbook` also saves `.csv`, `.tsv`, `.html`, `.xml`, `.json`,
  `.jsonl`, `.md`, `.dbf`, `.slk`, `.dif` and `.xlt`.
- `formula_locale` on `elixcee.load_workbook` and `elixcee.Vm`, a
  `Vm.formula_locale` property, and the CLI `--formula-locale` option.
- `rust-version` in the manifests: 1.95 for `elixcee`, `elixcee-wasm` and
  `elixcee-mcp`, 1.85 for `elixcee-types`.

### Changed
- `elixcee-wasm` 0.1.19 and `elixcee-mcp` 0.1.9 track `elixcee` 1.7.0;
  `elixcee-types` stays at 0.7.0.

### Fixed
- Saving keeps `<pageSetup>` that refers to printer settings, and a worksheet's
  `<extLst>` (x14 conditional formats and data validations, sparklines,
  slicers).
- Saving keeps form controls, embedded objects, and drawings whose links point
  at a file or a cell.
- Reading an HTML table saved as `.xls` no longer panics when a bare `&` is
  followed by multibyte text.
- `validate` and `repair` no longer panic on a part name with `%` before
  multibyte text.
- Formula results now match Excel for odd-coupon bonds, annuities with very
  small rates, `INDEX` on one row and `INDEX:INDEX` ranges, array use of
  `LEN`/`ABS`/`ISNUMBER`/`SEARCH`, `ROWS(OFFSET)`, `LARGE`/`SMALL` with a
  fractional k, `LINEST` without an intercept, ja-JP `CHAR(128..159)` and
  text-constant defined names.
- A formula function given an error value now returns that error: `SUMSQ`,
  `DEVSQ`, `GEOMEAN` and others returned `NaN`, and `GCD`, `STDEVPA` and others
  returned `#VALUE!`.
- VBA: Excel error numbers for `WorksheetFunction` failures, `Sqr` of a
  negative number and missing sheets; `vbObjectError`; relative references in
  multi-cell `Formula`/`FormulaR1C1`; `FillDown`, `ClearFormats`; reading
  `Application` settings; ja-JP month, weekday and era names; `CStr` precision;
  by-value parenthesized arguments; `.Offset(...).Value` in `With`.
- VBA `Format` with a named number format (`currency`, `fixed`, `standard`,
  `percent`, `scientific`, `yes/no`, `true/false`, `on/off`) returned the bare
  number instead of applying the format.

## [1.6.0] - 2026-12-28

### Breaking
- `elixcee-types`: `Variant` has a new `Currency(i64)` case (units of 0.0001),
  so exhaustive `match`es over it need another arm. `elixcee-types` is 0.7.0;
  `elixcee-wasm` 0.1.18 and `elixcee-mcp` 0.1.8 track `elixcee` 1.6.0.

### Added
- Per-VM formula locale, `en-US` (default) or `ja-JP`
  (`set_formula_locale` in Rust and Python), covering `TEXT`, `DOLLAR` and VBA
  numeric text conversions.
- VBA `Currency` keeps its fixed-point subtype through `CCur`, typed arguments,
  declarations and arithmetic. Cells and saved files still hold numbers.
- `run_and_save(..., trigger_events=True)`: `Workbook_BeforeSave` can cancel
  publication.
- `INDEX(...)` can be the right endpoint of a range, as in
  `SUM(A1:INDEX(A1:A10,4))`.
- Experimental host API, behind the `host` cargo feature (off by default): run
  VBA against another application's objects through the `VbaHost` trait. See
  `docs/host-api.md`.
- PyPI wheels for Linux on RISC-V (riscv64), CPython 3.10 and later.

### Changed
- VBA copy and paste keeps formulas (with relative references adjusted),
  values, formats and column widths apart, supports `PasteSpecial` arguments,
  and fires `Worksheet_Change` for the destination.
- VBA numeric conversions and `IsNumeric` accept full-width digits, grouping
  separators, a Unicode minus and accounting negatives; unsupported text raises
  Type mismatch (13).
- `ListRows.Add(Position:=...)` inserts at the requested position.

### Fixed
- Closer match with Excel for Mac: Bessel functions, `CUMIPMT`/`CUMPRINC`,
  `WORKDAY.INTL`/`NETWORKDAYS.INTL`, `FACTDOUBLE(-1)`, `DATEDIF` "YD",
  `CHISQ.TEST`, `IMSEC`, `ASINH`, `DB`, `HLOOKUP`/`VLOOKUP` error precedence,
  `MROUND` midpoints, scientific format rounding and linear
  `FORECAST.ETS` series.
- `Resume`, `Resume Next` and `Resume label` continue from the failed statement.
- Rich and phonetic shared strings stay with their own cell, even when the
  visible text is the same.
- CR and CRLF in XML text are normalized to LF when read.
- Pivot caches are written where the workbook schema expects them.
- Array formulas loaded in Python evaluate as they do in Rust.
- The GitHub Release, wheel and crate include the third-party notices.

## [1.5.0] - 2026-12-27

### Added
- Save as `.fods` (flat XML) and `.ots` (template).
- Save as `.xlsb` and `.xls` (Excel 97-2003): values, formulas, number
  formats, merged ranges and sheet visibility.
- Save as `.csv`, `.tsv`, `.html` and SpreadsheetML 2003 `.xml`, and
  `elixcee convert` between any readable and writable formats.
- More input formats open directly: `.fods`, `.ots`, `.xlt`, `.xla`, `.xlam`,
  `.csv`, `.tsv`, `.tab`, `.txt`, `.html`, `.htm` and SpreadsheetML 2003
  `.xml`. CSV and TSV values are typed as `elixcee convert` types them.
- dBASE (`.dbf`), SYLK (`.slk`) and Data Interchange Format (`.dif`) tables
  open as workbooks. SYLK formulas and number formats are kept.
- `.ods` formulas are read (converted to Excel syntax), so they recalculate
  and survive a save as `.xlsx`.

### Changed
- `.ods` output keeps formulas, merged ranges and number, percentage, date
  and time formats, and stores runs of empty rows and cells compactly. Line
  breaks and repeated spaces in text survive.
- `RowReader` (and Python's `open_stream`) reads large sheets faster: cells are
  scanned on a second thread between decompression and the caller, and the
  usual `r`, `s` and `t` cell attributes take a shortcut, which other `.xlsx`
  reads use too. A 200,000 × 8 sheet takes 0.24 s
  instead of 0.35 s on four cores, 0.44 s instead of 0.58 s on one (#221).
  On four or more cores the cells are scanned on two threads: a 400,000 × 8
  sheet takes 0.41 s instead of 0.64 s, and a 1,000,000 × 4 sheet of numbers
  0.48 s instead of 0.98 s, compared with one scanning thread (#241).

### Fixed
- `.ods`: a value repeated in neighbouring cells or rows was kept only in the
  first one. Line breaks and repeated spaces inside a cell were lost, comment
  text was mixed into the cell's value, and sheet names were lowercased.
- `reader::rows::sheet_names` and `sheet_names_from_reader` list the sheets of
  a workbook whose worksheets exceed the default size limits. Only
  `xl/workbook.xml`, the part they read, is held to them (#240).

## [1.4.0] - 2026-12-26

### Changed
- In a workbook loaded from `.xlsx`/`.xlsm`, a formula that is not an array
  formula now takes one cell of a range where one value is wanted (implicit
  intersection), as Excel does: `=A1:A3*2` in row 2 gives twice `A2`. Formulas
  set after loading and array formulas keep their array results.
- Exact-match lookups tell `0.1+0.2` from `0.3`, and `VLOOKUP`/`HLOOKUP` accept
  wildcards.
- Faster: loops, arithmetic and `If`, string functions, function calls, array
  elements, user-defined type fields, `UsedRange`, AutoFilter, Find, Sort, and
  reading and writing ranges.

### Fixed
- `Range(...).Calculate` recalculates. It and other methods a range does not
  support, such as `Range(...).Add` or `.Move`, used to overflow the stack and
  crash the process; the unsupported ones now report "not implemented", and
  `Range(...).PrintOut` is skipped as on a worksheet. A `With` block on an
  AutoFilter object no longer crashes.
- `repair` and CSV/TSV export replace an existing output file only after the new
  file is complete. A failure part way used to leave the old file damaged.
- Closer to Excel: `LINEST` with columns far from zero, `BESSELJ`/`BESSELY` of
  large arguments (`BESSELJ(100,2)` was wrong by 25 orders of magnitude), names
  that refer to several areas, `MROUND`, `TBILLEQ`, `PRICEMAT`/`YIELDMAT` on
  basis 1, `IMTAN`/`IMSEC`/`IMCOT`, `MDETERM`, `FORMULATEXT`, `RANK.AVG` and
  numbers of 16 or more digits joined to text.
- `COUNTIF` and friends with a wildcard count text only (`"*"` also counted
  numbers and blanks). `BESSELK` of large arguments returned garbage.
  `TREND` honours a FALSE constant, approximate lookups stop at an exact hit,
  `MATCH` of a key above a descending list is `#N/A`, and `VDB` from a
  fractional period, `YEARFRAC` basis 0, `FACTDOUBLE`, `GAMMALN` and `RATE`
  follow Excel.

## [1.3.2] - 2026-12-25

### Security
- A single formula can no longer crash the process with a long reference chain
  or an oversized array. The new limits are listed in `docs/limits.md`.

### Changed
- Recalculating a workbook with cross-sheet or defined-name formulas reuses the
  parsed formulas and dependency order, so a macro that writes a cell and reads
  a result is many times faster.
- Faster loops that write a formula and read its result, `Range.Value = array`
  writes, sorting, `SpecialCells`, ByRef array arguments and module-level string
  appends.

### Fixed
- Reference unions `(A1:A3,B1:B3)` work in `SUM`, `LARGE`, `RANK`, `AREAS`,
  `INDEX` and other functions, as do intersections `A1:B5 B3:C10` and ranges
  such as `A1:A3:B5`. A one-row or one-column range used as a single value takes
  the cell in the formula's row or column.
- Coupon functions (`COUPDAYBS`, `COUPDAYSNC`, `PRICE`, `YIELD`, `DURATION`)
  count end-of-February and 31st days as Excel does.
- `LOOKUP` accepts a two-dimensional array, `MATCH` with `-1` stops at a first
  item equal to the key, `DOLLARDE`/`DOLLARFR`, `AND`/`OR`, `FIXED` and `VALUE`
  follow Excel more closely.
- `Rows(n).Copy Rows(m)` and `Columns(n).Copy Columns(m)` now copy.
- `FORMULATEXT` no longer returns an empty string for a formula recalculated in
  the same pass.
- Inserting or deleting rows in a sheet with long blank stretches visits only
  the used rows.
- `jsonl_to_xlsx` refuses decimals a float cannot hold, such as
  `9007199254740993.0`, instead of rounding them silently.
- `openpyxl.formula.translate.Translator` moves `A1#` and `@A1` like `A1`.
- `WorksheetFunction` calls over ranges with several areas or on several sheets
  follow Excel's rules for blanks, text and Booleans.
- Undo inside an edit transaction followed by an abort no longer loses an
  undo step. `undo`/`redo` now return `False` while a transaction is active.
- A failure in a compression thread while saving is reported as an error. It
  could hang the save, or report success for a damaged file.

## [1.3.1] - 2026-12-25

### Security
- VBA source with unbalanced nested parentheses no longer hangs the parser.
  Parse time doubled with every open parenthesis, so a macro of about 200 bytes
  could run practically forever. Parsing steps are now limited and such source
  gets a parse error. Earlier versions are affected too.

### Changed
- Repeated `WorksheetFunction` lookups and formulas set one at a time over large
  or whole-column ranges are much faster.
- Copying whole rows or columns, `CountIf`/`Sum`, `Range.Find`, `AutoFit`, and
  inserting and deleting rows are faster.

### Fixed
- `WorksheetFunction.Average`/`Min`/`Max`/`Sum`/`Count` over a range ignore blank
  cells, text and Booleans, as Excel does. Blank cells used to count as 0 in
  `Average` and `Min`.
- Copying many whole rows no longer exceeds the cell limit.
- Formulas using a one-cell defined name evaluate to a value, so a macro can
  read them.

## [1.3.0] - 2026-12-25

### Changed
- Formulas match real Excel (Excel for Mac 16.108) much more often: 1,305 of
  1,370 reference formulas, up from 926. **Some formulas now return a different
  result or error value than in 1.2.2.** The main areas:
  - Comparisons and number-to-text conversion use 15 significant digits. Text
    such as `"50%"`, `"1,000"` or a date converts to a number as in Excel, and
    an empty cell equals `0`, `""` and `FALSE`.
  - Floating-point noise (`=0.1+0.2-0.3`) is dropped only in the last step of a
    formula, so `=0.1+0.2-0.3=0` is `FALSE`.
  - `AND`, `OR`, `MIN`, `MAX`, `AVERAGEA` and the statistics functions treat
    text, booleans and blanks in ranges as Excel does; so do criteria such as
    `"<>a*"`.
  - Rounding functions, `MOD` and out-of-range errors.
  - Approximate `VLOOKUP`, `HLOOKUP`, `MATCH` and `LOOKUP` use Excel's binary
    search, so unsorted data gives Excel's result instead of an error.
  - Distribution functions are computed to full double precision, and legacy
    names such as `NORMSDIST` and `CHIDIST` take their own arguments.
  - `CONVERT` units, date and time parsing, `ROMAN`, complex numbers, `TEXT`
    fractions, `ADDRESS`, and bond, coupon and depreciation functions.
- VBA source nested deeper than 64 levels, with more than 512 operators or
  chained members in one statement, or with more than 512 `ElseIf` branches is
  rejected with a parse error.

### Added
- `.xltx` and `.xltm` templates can be saved and loaded, and `wb.epoch` can be
  set on a new workbook before dates are written.
- `elixcee.openpyxl`: `formatting.rule.Rule` with `styles.differential.DifferentialStyle`,
  `cell._style` copying, `ws.sheet_view.selection`, and the sheet-local defined
  names of a loaded workbook. Error strings such as `"#N/A"` are saved as error
  cells, and control characters raise `IllegalCharacterError`.
- `elixcee.openpyxl`: openpyxl's `utils` (range and coordinate helpers, date
  serials, `dataframe_to_rows`, exceptions), `formula.Tokenizer` and
  `Translator`, `CellRange`, `ws.move_range`, `ws.auto_filter`, `del ws["A1"]`,
  `cell.data_type`, `cell.has_style`, `wb.epoch` and
  `DefinedName.destinations`. A broken `.xlsx` raises `InvalidFileException`.
- `elixcee.openpyxl`: `Workbook(write_only=True)`, `WriteOnlyCell`,
  `ColumnDimension` / `RowDimension` assignment.
- `elixcee.openpyxl`: `cell.font`, `fill`, `border`, `alignment` and `protection`
  read and write with `Font`, `PatternFill`, `Border`, `Side`, `Alignment` and
  `Protection` objects (also `Vm.get_style`); `load_workbook` and `save` accept
  binary file objects such as `io.BytesIO`; `DataValidation`, conditional
  formatting rules and `Table` objects work as in openpyxl.
- `elixcee.openpyxl.chart`: `BarChart`, `LineChart`, `AreaChart`, `PieChart`,
  `DoughnutChart`, `ScatterChart`, `RadarChart` and `ws.add_chart`, on new or
  loaded workbooks (`Vm.add_sheet_chart`).
  Also 3-D, bubble, surface, stock and pie-of-pie charts, combined charts with
  a second axis, series colors, markers, point colors, trendlines, data labels
  and axis limits and formats.
- `USDOLLAR` formula function (same as `DOLLAR`).
- `Vm.set_style(fill={"type": "none"})` removes a cell's fill.

### Security
- Extremely nested VBA source no longer overflows the stack and aborts the host
  process.
- Macros and formulas can no longer exhaust memory with oversized strings,
  arrays, ranges or retained data (1 GiB per run by default,
  `Vm::max_retained_bytes`). Formula text results are capped at 16 MiB. See
  [resource limits](docs/limits.md).
- Long-running formula functions are bounded, and recalculation respects
  deadlines, including in the MCP server.
- `repair` and delimited conversion refuse to write through symbolic links.
- Added a [security policy](SECURITY.md).

### Fixed
- `Vm.add_chart`: area charts no longer write a marker element the chart schema
  does not allow, and bar series use literal colors so they show in workbooks
  without a theme.
- A chain of operators on a range, such as `=1<A1:D9*2+3-4`, took twice as long
  for every added operator (a 65-character formula could run for half an hour);
  each operand is now evaluated once. Mixing a column and a row in such a chain,
  as in `=(A1:A3*B1:D1)+1`, now gives the full grid instead of `#VALUE!`.
- `INDEX` works on the results of `TREND`, `GROWTH`, `FREQUENCY`, `MMULT` and
  `MINVERSE`, and `LARGE`/`SMALL` accept an array of `k`.

### Performance
- Recalculating after a single value edit (`Vm.set_cell`, VBA cell writes) now
  evaluates only the formulas that depend on that cell, on a single-sheet
  workbook whose formulas read nothing but their own references (300,000
  formulas: about 0.96 s to 0.02 s).
- Full recalculation is faster, most of all when many formulas read the same
  range (8,000 `COUNTIF`/`SUMIF`-style formulas: seconds to about 0.04 s), and in
  workbooks with cross-sheet references or defined names (about 3 times).
- VBA: `End(xlUp)`, `CurrentRegion`, `ClearContents`, `Merge`, `ReDim Preserve`,
  `Range.Replace`, `Range.Find`, string appends, row insert/delete, AutoFilter,
  Dictionary and Collection lookups, and array access and arguments no longer
  repeat work that grew with the sheet or collection size.
- `elixcee.openpyxl` is much faster on large sheets: `ws.append` no longer scans
  the whole sheet for every row (100,000 rows now take under a second instead of
  more than 90), and reading a cell is one call instead of three.
- Release builds (CLI, MCP server, Python wheels) use full LTO with one codegen
  unit, and cell parsing in the `.xlsx` reader is cheaper. On 1M cells (4 vCPU
  Linux, median), `load_workbook` and edit+save were about 20% faster, and
  `read_values` and in-memory write about 6-9% faster. Crates that depend on
  `elixcee` use their own profile and only get the code changes.

## [1.2.2] - 2026-12-20

- Added Python APIs to export worksheet ranges to Parquet and JSON Lines and
  import tables into new XLSX workbooks. Parquet requires the optional
  `elixcee[parquet]` dependency.
- Added bounded streaming import, cancellation, explicit schemas and date
  handling, and optional formula recalculation. See the tabular interchange
  guide for supported types and conversion limits.

## [1.2.1] - 2026-12-19

- Corrected `F.DIST` probability density, including zero-input boundaries
  and Excel’s truncation of fractional degrees of freedom.
- Editing and saving an XLSX workbook preserves imported error types such
  as `#SPILL!`, `#CALC!` and `#BUSY!`, including formula caches and
  unrecognized codes explicitly marked as errors in the source.
- Row and column sorts move direct cell formatting, including styled
  blanks and pending number formats, together with the cell contents.
- Python: added rich-text authoring, more openpyxl-compatible sheet
  properties, and preservation of rich inline strings.
- Read workbooks containing chart, dialog and Excel 4.0 macro sheets.
  Fixed XLSB short-cell and XML encoding handling, wrote non-finite
  numbers as Excel errors, and reduced bulk range-write overhead.
- The WASM bridge (0.1.12) and MCP server (0.1.2) track elixcee 1.2.1.
  The shared types crate remains at 0.6.0.

- Defined names now follow sheet and row/column edits the way Excel does
  (found while checking openpyxl's open issues, e.g. #2338 and #1273,
  against elixcee). `move_sheet` and `delete_sheet` no longer drop every
  defined name on save: each sheet-scoped name's `localSheetId` follows its
  sheet to its new tab position, a deleted sheet's own names go with it, and
  workbook names that pointed at it become `#REF!`. Inserting a sheet before
  others (`set_sheet(name, index)`, VBA `Sheets.Add Before:=`) no longer
  leaves print areas and print titles on the wrong sheet. Inserting or
  deleting rows and columns now updates print areas, print titles and named
  ranges in the saved file; a print area or print-title band that is deleted
  entirely is removed rather than written as `#REF!`.
- Text that XML cannot carry as is now round-trips through other readers
  (found while checking openpyxl's open issues against elixcee). A carriage
  return is written as `&#13;`, not raw, so Excel, openpyxl and other XML
  readers no longer turn it into a line feed. U+FFFE and U+FFFF are written
  as `_xFFFE_`/`_xFFFF_` instead of making the part invalid XML. Line breaks
  and tabs in data-validation messages and hyperlink tooltips are written as
  character references, so they are no longer flattened to spaces. The
  stream writer (`create_stream`) now escapes control characters and protects
  a literal `_xHHHH_` the same way `save_workbook` does, and comment text is
  read with `_xHHHH_` escapes decoded.
- Rich text in cells keeps its formatting when a workbook is saved after an
  edit (found while checking openpyxl's open issues, e.g. #2243 and #2298,
  against elixcee). When the shared-string table had to be rebuilt, a cell
  with several runs (bold words, colors, a whitespace-only run between bold
  runs) was written back as plain text; the source `<si>` element with its
  runs is now reused, the same way furigana readings already were. A cell
  given a new value is written as plain text as before.
- Streaming row reader, issue #166: `RowReader::open` and
  `rows::sheet_names` take any `AsRef<Path>` (so `&str` callers still work),
  and open files whose path is not UTF-8, such as Japanese or Chinese names
  left in CP932/GBK by a Windows ZIP. Workbooks with sheets whose names
  differ only in case (`Data` and `data`) now open there; a sheet name picks
  the exact match first, then the first sheet equal ignoring case. The other
  readers still reject such workbooks.
- Python: `Vm.set_cell`, `set_range`, `append_row` and `StreamWriter.append`
  (and `create_stream` writers) accept `datetime`, `date`, `time` and
  `timedelta`, including pandas `Timestamp`/`Timedelta`/`NaT` and numpy
  `datetime64`/`timedelta64`. They used to raise `TypeError: Unsupported cell
  value type`; only the openpyxl and pandas layers converted them. Values are
  written as Excel serials (in the workbook's 1900 or 1904 date system) with
  a `yyyy-mm-dd h:mm:ss`, `yyyy-mm-dd`, `h:mm:ss` or `[h]:mm:ss` number
  format; a cell that already shows dates keeps its format, and a stream
  column's own number format wins. A timezone-aware datetime is written as
  its wall-clock time, and `NaT` as an empty cell. Found while checking the
  xlwings issue tracker for date conversion bugs.
- Lower peak memory when opening a workbook: the loader no longer builds a
  second full-size list of converted cell values before filling the sheet.
  The cells go straight from the scanner's list into the sheet. On 1M cells
  (4 cores, median of 3), open-edit-save peaks at about 104 MiB instead of
  158 MiB, and `load_workbook` at 103 MiB instead of 114 MiB, with the same
  run time.
- Python: `create_stream` and `create_stream_bounded` take the stream
  writer's formatting options (issue #163): `sheet_name` (any language),
  `column_widths` and `number_formats` per column (`"0.0000"` and the like
  keep cells numeric), and a styled first row with `header_bold`,
  `freeze_header` and `autofilter`. All are keyword-only; the defaults write
  the same file as before, and invalid options raise `ValueError` before the
  output file is touched.
- VBA: a `Range` object variable now follows row and column inserts and
  deletes, as in Excel (`Set r = Range("B5")` then `Rows(2).Insert` leaves
  `r` at `B6`); a range whose cells are all deleted becomes `Nothing`.
  Methods called on a `Set` range variable (`r.Insert Shift:=xlDown`,
  `r.Delete`, `r.Select`, `r.AutoFit`, `r.Copy Range("D1")`) now run like the
  chained `Range("A1").Delete` form instead of failing. Found through the
  xlwings issue tracker (xlwings #2621, #2811).

## [1.2.0] - 2026-12-18

- `elixcee-types` 0.6.0 (breaking: `Variant::Str` holds `Text`,
  `Variant::Array` a `ThinVec`), `elixcee-wasm` 0.1.11 and `elixcee-mcp` 0.1.1
  track `elixcee` 1.2.0. `@elixcee/xlsx` stays at 0.1.3. 1.2.0 has breaking
  Rust API changes (below); the Python and JavaScript APIs are unchanged.

- Reader fixes found by comparing the streaming row reader with Calamine
  (issue #157):
  - A text formula's cached value (`t="str"`) keeps its leading and
    trailing spaces, as in Excel (`=" padded "`); it was trimmed unless the
    `<v>` had `xml:space="preserve"`. Applies to every `.xlsx` reader.
  - Text in a number cell (`<c><v>abc</v></c>`, no `t` or `t="n"`), invalid
    but written by some tools, is read as text instead of the cell being
    dropped. Applies to every `.xlsx` reader.
  - `RowReader::row_meta()` gains `CellMeta::error`: set for `t="e"` cells,
    so newer error codes without an `ExcelError` value (`#SPILL!`, `#CALC!`,
    `#BUSY!`, ...), which come back as text, can be told from text.
- **Breaking (Rust API, next release is 1.2.0):** a sheet's cells are now an
  `elixcee::CellMap` instead of a `HashMap<(u32, u32), CellContent>`. It
  affects `Vm::get_sheet_cells`, `formula::evaluate` and the
  `formula::calculate_workbook*` / `workbook_has_formula_cycle*` functions.
  `CellMap` keeps each row's cells in column order and finds rows through a
  page table, so it has the `HashMap` methods the crate used (`get`,
  `get_mut`, `insert`, `remove`, `contains_key`, `entry`, `retain`, `iter`,
  `keys`, `values`, `len`, `FromIterator`, `From<[..; N]>`, ...) but
  iterates in row, then column order. Code that builds one with
  `HashMap::new()` / `HashMap::from(...)` switches to `CellMap::new()` /
  `CellMap::from(...)`; the Python and JavaScript APIs are unchanged.
  Loading no longer hashes every cell and saving no longer sorts them: on
  1M cells (4 cores), open-edit-save drops from about 440 ms to about 300 ms
  and its peak memory from about 249 MiB to 184 MiB; `load_workbook` drops
  from about 510 ms to 290 ms (244 -> 174 MiB) and building a sheet in a
  `Vm` and saving it from about 550 ms to 350 ms.
- Less memory per loaded row: a loaded sheet's rows are stored at their
  exact size, and rows filled cell by cell grow by half instead of
  doubling. On 1M cells, open-edit-save peaks at about 119 MiB instead of
  155 MiB (single run), `load_workbook` at 131 instead of 168 MiB, and
  building a sheet in a `Vm` and saving it at 166 instead of 190 MiB.
- **Breaking (Rust API, also `elixcee-types`):** cell text and arrays
  take less memory. `Variant::Str` holds an `elixcee_types::Text` instead of
  a `String`, and `Variant::Array` a `thin_vec::ThinVec<Variant>` (re-exported
  as `elixcee_types::ThinVec`) instead of a `Vec<Variant>`, so a `Variant`
  is 24 bytes instead of 32 and a `CellContent` 48 instead of 56.
  `reader::SheetCell::Str` holds a `Text` too. `Text` keeps strings of up to
  15 bytes inline (no heap allocation) and shares longer ones on clone, so
  every cell that shows the same shared string points at one copy. It derefs
  to `&str`, compares with `str`/`String`, and converts from and to `String`
  (`.into()`, `String::from`); `ThinVec` derefs to a slice and converts from
  and to `Vec`. Code that builds `Variant::Str(s)` from a `String` adds
  `.into()`; the Python and JavaScript APIs are unchanged. On 1M cells
  (4 cores, median of 3), open-edit-save drops from about 340 ms to 280 ms
  (peak 175 -> 158 MiB), `load_workbook` from about 290 ms to 240 ms
  (150 -> 115 MiB), and building a sheet in a `Vm` and saving it from about
  400 ms to 310 ms (197 -> 159 MiB).

## [1.1.1] - 2026-12-18

- `elixcee-wasm` 0.1.10 tracks `elixcee` 1.1.1. `elixcee-types` stays at
  0.5.0, `elixcee-mcp` at 0.1.0 (it builds against 1.1.1 when installed) and
  `@elixcee/xlsx` at 0.1.3.

- Streaming row reader (`reader::rows::RowReader`), issue #151: what a
  caller needs to replace another `.xlsx` reader with it.
  - `row_meta()` gives each cell of the row just returned its style (the
    `s` index) and whether it was a `t="d"` cell; `number_format(style)`
    gives the style's `numFmtId` and custom format code, and
    `is_date_style(style)` classifies it as `read_typed_values` does.
  - `t="d"` cells (ISO 8601 date text) are returned as text instead of being
    skipped.
  - `date1904()` and `sheet_names()` on an open reader, and
    `rows::sheet_names(path)` / `rows::sheet_names_from_reader(reader)` to
    list sheets without reading one.
  - `RowReader::open_bytes(Vec<u8>)` and `RowReader::open_reader(reader)`
    open a workbook held in memory (for example one decrypted from a
    password-protected file).
  - The shared strings table is kept in one buffer: peak memory on a
    300,000-row sheet with ~300,000 shared strings drops from 33 MB to 14 MB.
- Faster reads of large worksheets: a worksheet is now scanned in chunks of
  rows while it is still being decompressed, instead of after. `read_values`
  on 1M cells (100k rows x 10 columns, 4 cores) takes about a third less
  time; `load_workbook` gains a little. Peak memory is about the same.
- Faster open-edit-save of large workbooks: putting a loaded sheet's cells in
  hash-table order and putting a sheet's cells in row order before saving
  now each run on up to four threads. On 1M cells (4 cores) these two steps
  drop from about 80 ms to about 30 ms; peak memory is unchanged.
- Saving a workbook loaded from a file no longer decompresses each large
  (1 MiB+) worksheet of the source again to copy the parts around its cells:
  those parts are kept from loading and used when the source entry is still
  the same (same CRC-32 and sizes). Saves 20-25 ms per 1M-cell sheet.
- Faster writing of decimal numbers: `XlsxStreamWriter` and saves format
  `f64` cell values with a shortest-digits formatter (`zmij`, native builds
  only), falling back to Rust's own formatting wherever the two could
  differ, so files are byte-identical. Stream writing 1M cells (a third of
  them decimals) takes about 20% less time.

## [1.1.0] - 2026-12-17

- `elixcee-types` 0.5.0 (the boxed `Variant::VbaArray`/`Variant::Record`
  below), `elixcee-wasm` 0.1.9 tracks `elixcee` 1.1.0, and the new
  `elixcee-mcp` 0.1.0 is published for the first time. `@elixcee/xlsx` stays
  at 0.1.3. Two small Rust API changes make this a minor release: the boxed
  `Variant` payloads and the new `TextOptions` fields `decimal`/`thousands`
  (see their entries below).

- Faster streaming row reader (`reader::rows::RowReader`, Python
  `open_stream`), issue #147: reading 300,000 rows x 8 columns takes about
  0.4 s instead of 6.6-6.9 s (about as fast as `read_values`), still in a
  few MB plus the shared strings. Plain rows are decoded by the byte scanner
  `read_values` uses (anything unusual still goes to the full parser, with
  the same values and errors), shared-string indices are checked as each
  cell is read, the worker thread hands rows over 128 at a time, and rows
  are decoded on the caller's thread so cell strings are not freed across
  threads.
- European languages ([docs/european.md](docs/european.md)): number-format
  locale tags for 23 European languages (`[$-40E]`/`[$-hu-HU]` Hungarian,
  `[$-407]` German, `[$-40C]` French, Spanish, Italian, Portuguese, Dutch,
  Polish, Czech, Slovak, Russian, Ukrainian, Swedish, Danish, Norwegian,
  Finnish, Greek, Turkish, Romanian, Croatian, Slovenian, Bulgarian) show
  Excel's month, weekday and AM/PM names in `TEXT`, VBA `Format` and cell
  text; they showed English names. Every name was measured in Excel for Mac.
  Under such a tag `A/P` shows the full marker and `mmmmm` the first letter of
  the localized month, as in Excel.
- CSV/TSV: `elixcee convert --decimal , --thousands space|.|'` and Python
  `read_csv(..., decimal=",", thousands=" ")` / `write_csv(..., decimal=",")`
  read and write the decimal comma and grouped numbers of European Excel
  exports (the delimiter defaults to `;` with a decimal comma). `cp1250`–
  `cp1257` are accepted as names for the Windows code pages. **Rust API:**
  `TextOptions` has two new fields, `decimal` and `thousands`; code that
  builds it without `..TextOptions::default()` must add them.
- `UPPER`, `LOWER` and VBA `UCase`, `LCase`, `StrConv` change one letter at a
  time as Excel does: `UPPER("straße")` is `STRAßE` (it was `STRASSE`).

- New `elixcee-mcp` crate: an MCP (Model Context Protocol) server over
  stdio, so AI assistants such as Claude can open workbooks, read and write
  cells and formulas, recalculate, run or check VBA in the sandboxed VM, and
  save. File access is limited to the `--root` folders; a macro or write
  changes the open workbook only if it fully succeeds; saving never replaces
  a file unless asked. Install with `cargo install elixcee-mcp`; release
  binaries are named `elixcee-mcp-<platform>`.
- VBA: merged cells. `Range.Merge` (also `Across:=True`), `Range.UnMerge`,
  `Range.MergeCells` (read and write) and `Range.MergeArea` now run on any
  Range, Range variable, `Selection` or `With` block, and the merges are saved
  with the workbook. They used to be skipped (I1002). As in Excel, merging keeps
  only the upper-left value and absorbs any merge the range touches.
- VBA: a reversed address such as `Range("D2:B1")` (also `Range("3:1")`,
  `Range("C:A")` and computed addresses) means the same cells as `B1:D2`, as in
  Excel. `.Address` returned `$D$2:$B$1` and writes went to the wrong cells.
- Faster writing (1M cells, 100k rows x 10 columns, 4 cores): the stream
  writer (`XlsxStreamWriter`, Python `create_stream`) takes about 40% less
  time, saving a workbook about 14% less and load + one-cell edit + save
  about 9% less. Large worksheets are now compressed on up to four threads
  in independent pieces joined into one Deflate stream (files grow under
  1%), and a save gives each shared string its index while the worksheets
  are written instead of in a separate pass over every cell. The ZIP
  container is written by elixcee itself (`src/zip_out.rs`), without ZIP64:
  each part already had to stay under 4 GiB, and now the whole file does too.
- Faster loading (same workbook): `load_workbook` takes about 23% less
  time and load + one-cell edit + save about 17% less (including the
  writing gains above). Loading now scans a large worksheet on several
  threads, as `read_values` already did, also collecting formulas, styles
  and row heights/hidden rows from each piece.
- VBA filtering: `Range.AutoFilter` now understands comparison criteria
  (`">5"`, `"<>x"`), wildcards, blanks/non-blanks, `Criteria2` with
  `Operator:=xlAnd`/`xlOr`, value lists (`Array(...)` with
  `xlFilterValues`), date groups and the top/bottom-N operators. Before, any
  criteria was compared as plain text, so `">5"` hid every row. It works on
  `ws.Range(...)`, Range variables, `With` blocks and tables
  (`lo.Range.AutoFilter`), and a filter on another sheet reads that sheet's
  cells (it read the active sheet). Also new: `ws.ShowAllData`,
  `ws.AutoFilterMode`, `ws.FilterMode`, the `AutoFilter` object
  (`ws.AutoFilter.Range`, `.ShowAllData`), `Range.AdvancedFilter` (in place
  or copied, with `Unique:=True`), and copying `SpecialCells(xlCellTypeVisible)`
  of a filtered list as one block. A bare `.AutoFilter` on a filtered sheet
  now turns the filter off, as in Excel.
- VBA: a macro that writes cells and then reads a formula cell now gets the
  recalculated result, as in Excel's automatic calculation (it got the value
  from before the write until the macro ended). Applies to `Range`/`Cells`
  reads on any sheet, cross-sheet formulas, filters and `WorksheetFunction`
  range arguments. Reads of plain values never trigger a recalculation;
  under `Application.Calculation = xlCalculationManual` values stay as they
  were until it is switched back.
- Formulas: `SUBTOTAL` leaves out rows a filter hides (101–111 also rows
  hidden by hand), and `AGGREGATE` options 1, 3, 5 and 7 leave out hidden
  rows. Before, hidden rows were always counted.
- Filters compare text without regard to case, as Excel does (`"apple"`
  matched only `apple`, not `Apple`); this also applies to filters set from
  Python.
- VBA (accounting and month-end macros): `v = ws.Range("A1:G100").Value`
  is now a 2-D array `v(1 To rows, 1 To columns)` as in Excel. It was a flat
  0-based list, so `v(i, 3)` and `UBound(v, 2)` were wrong. Writing an array
  to `Worksheets("x").Range(...)` no longer stores "[array]" in every cell,
  and a one-row or one-column array repeats across a larger range.
- VBA: `CreateObject("Scripting.Dictionary")` gives the in-memory dictionary
  (it stopped the run as a blocked external effect). Reading a missing key
  (`d(k) = d(k) + amount`) adds it with an Empty value, `d.Item(k) = v`
  works, and `""` is a valid key.
- VBA: `With Worksheets("x").Range("A1:B9")` / `.Cells(r, c)` blocks parse
  (they were a parse error), `MsgBox(...)` can be used as a function (it
  returns the default button) with `vbYesNo`/`vbQuestion` and the other
  button constants, `Application.Calculate` parses, and a bare `DoEvents` is
  no longer reported as skipped.
- VBA: `WorksheetFunction.Max/Sum/CountIf/...(ws.Range("A:A"))` on whole
  columns works, and a single-cell criterion on another sheet
  (`SumIfs(journal.Range("E:E"), journal.Range("C:C"), budget.Range("B2"))`)
  is passed as its value instead of failing.
- Compatibility corpus: three month-end workflow cases on a Japanese journal
  workbook (totals per account, budget vs actual, department rollup).
- VBA (report formatting and printing): `Borders` (`LineStyle`, `Weight`,
  `Color`, `ColorIndex`, each edge, `BorderAround`), `Interior.ColorIndex` /
  `Font.ColorIndex`, `IndentLevel` and `NumberFormatLocal` run and are saved
  (they were skipped). `ws.PageSetup` (orientation, paper size, zoom or fit to
  pages, margins, centring, gridlines, headers and footers, `PrintArea`,
  `PrintTitleRows`/`Columns`) is kept and written to the saved file;
  `Application.InchesToPoints` / `CentimetersToPoints` work. Saving a loaded
  workbook now keeps its headers, footers, print options and page breaks
  (they were dropped).
- VBA: `Names.Add` defines a name that is saved and usable as
  `Range("Name")`; `ws.Copy`/`ws.Move` with `Before:=`/`After:=`,
  `ws.Tab.Color`, `ws.Calculate`, `ws.Columns(...)`/`ws.Rows(...)` on a sheet
  variable, `AutoFit`, `Range.Replace`, `RemoveDuplicates`, `AddComment`,
  `ClearComments` and `Hyperlinks.Add` run (they were skipped or failed), and
  `SpecialCells(...).Value = x` writes every area. `PrintOut` and
  `PrintPreview` are reported as skipped with a clearer reason.
- Compatibility corpus: a fourth month-end case formats and print-sets a
  budget report (sheet copy, borders, AutoFit, page setup, names, links).
- New `elixcee repair <file> [-o out] [--json]` and `elixcee.repair(path,
  output=None, overwrite=False)`: rebuilds a damaged `.xlsx`/`.xlsm` into a
  new file and lists every change. It recovers files whose ZIP directory is
  gone or truncated, re-reads malformed XML, drops dangling relationships,
  rebuilds missing package, workbook and content-type parts, and fixes the
  sheet, row, cell, merge and table problems `validate` reports. The input is
  never changed. See [docs/repair.md](docs/repair.md).
- `validate`: new `dxf-index` error for a conditional format whose `dxfId`
  is past styles.xml's `<dxfs>`. Strict OOXML workbooks (the
  `purl.oclc.org` relationships namespace) and parts whose names differ
  from their relationship targets only in letter case are no longer
  reported as broken.
- Reader: a UTF-8 byte-order mark before a part's XML declaration no longer
  fails the load with "non-whitespace text outside the root element".
- VBA sorting: `Range.Sort` takes up to three keys (`Key2`, `Order2`, `Key3`,
  `Order3`, also by position), `Header:=xlGuess`, `MatchCase`,
  `Orientation:=xlLeftToRight` and `DataOption:=xlSortTextAsNumbers`, works on
  Range variables (`r.Sort Key1:=r.Columns(2)`, a syntax error before) and
  inside `With`, and sorts a single cell's current region as Excel does
  (`Range("A1").Sort ...`). The macro recorder's form now runs:
  `ws.Sort.SortFields.Clear`, `.SortFields.Add`/`Add2` with `Order`,
  `CustomOrder` and `DataOption`, `.SetRange`, `.Header`, `.MatchCase`,
  `.Orientation`, `.Apply`, also on `ListObject.Sort`. Sorting follows Excel:
  numbers, text, logicals, errors, with blank cells last in both directions
  (blanks used to come first when ascending). Formulas in the sorted range
  now move with their rows, their relative references adjusted as Excel
  does (`=B2*C2` moved to row 5 reads `=B5*C5`); they used to be replaced by
  their values. Cell formatting stays in place. A key outside the sorted range
  is now an error, not a silent no-op. Sorting by cell color, font color or
  icon is refused rather than ignored.
- VBA: `Range("Sales[Amount]")`, `Range("Sales[[#All],[Amount]]")`,
  `Range("Sales[#Headers]")` and `Range("Sales")` name a table's cells, as
  the macro recorder writes them.
- Python: `Vm.sort_range` takes several keys (`keys=[2, (3, True)]`),
  `left_to_right=True` and `match_case=True`; the one-key form is unchanged.
- Reader: `.xls` workbooks are read by elixcee's own reader (OLE compound
  file and BIFF8/BIFF5 records) instead of calamine, which is no longer a
  dependency of the library (only of its tests). `.xls` now opens in every
  build; the `legacy-formats` feature only adds code-page decoding
  (Shift_JIS/GBK/Big5/EUC-KR text files and Excel 5.0/95 text). Checked
  against calamine on ten `.xls` files from Excel, LibreOffice, xlwt and
  SheetJS: every value matches. Also new: each cell keeps its real number
  format, defined names are loaded (so `=Total*2` calculates) and written
  to the saved `.xlsx`, the 1904 date system is kept, 3D references
  (`SUM(Jan:Mar!A1)`) and whole columns (`A:A`) are written as Excel does
  (calamine dropped the second sheet and wrote `A$1:A$65536`), and an array
  formula stays on its top-left cell. Reading is faster: 1.2 million cells
  in 0.24 s (0.40 s through calamine). Excel 5.0/95 formulas are read
  too. On 623 real-world `.xls` files (Apache POI, calamine, xlrd and
  ExcelDataReader test data) 563 open (554 before, and one panicked inside
  calamine), and 82% of recalculated formulas match Excel's cached value
  (69% before, mostly because defined names were missing). Damaged files
  read further: an unreadable number format, a damaged text cell or a byte
  left over before a `CONTINUE` record no longer refuses the workbook, and
  overlapping shared formulas take the one their cell points to.
- Formulas: a reference to a sheet whose name has non-ASCII capital
  letters (`=Расходы!A1`) failed recalculation with "unknown worksheet";
  sheet names are now compared case-insensitively in Unicode.
- VBA tables: a `ListObject` variable keeps working after `lo.Name = ...`
  (`lo.ListRows.Add` then failed with "the table would overlap another
  table"). Table objects now track the table's internal name, which a rename
  never changes; a rename to a name another table uses internally is refused.
- VBA tables: `Range("C1").Formula = "=SUM(Sales[Amount])"` is accepted and
  calculated (it raised "Expected ')' after arguments"), and renaming a table
  rewrites `Sales[...]` in every formula, as Excel does.
- Formulas: structured references to tables whose names differ only in
  digits or non-ASCII text (`Table1`/`Table2`, `売上`/`費用`) resolved to the
  same table.

- Reader: a small workbook whose cells all point at one huge shared string
  (Apache POI's `poc-shared-strings.xlsx`: 110 KB, one 1 MB string, 12,000
  cells) used up all memory while every cell got its own copy and the
  process was killed. Loading now stops with an error once a sheet's copied
  text passes the new `ReadLimits::max_sheet_text_bytes` (default 1 GiB).
  `read_values` still keeps such strings shared on its fast path.
- Faster and leaner on large workbooks (1M cells, 100k rows x 10 columns):
  load + one-cell edit + save takes about 40% less time and 40% less peak
  memory, `read_values` about a third less time, `load_workbook` about 18%
  less. An undoable cell edit now records only the cells it can change, not
  a copy of the whole workbook (it copied every cell on each edit and kept up
  to 128 such copies); undo history beyond 128 steps forgets the oldest step
  (it dropped the newest). Saving no longer re-reads the cells of the source
  worksheet XML, builds the shared-string table without sorting every string
  cell, and writes cells in row order without revisiting the cell map.
  `read_values` scans large worksheets on several threads.
- **Breaking (Rust API, `elixcee-types`):** `Variant::VbaArray` and
  `Variant::Record` now hold a `Box` (`VbaArray(Box<VbaArray>)`,
  `Record(Box<HashMap<String, Variant>>)`), which shrinks `Variant` from 56
  to 32 bytes and every stored cell from 80 to 56 bytes: about 50 MiB less
  memory per million loaded cells. Code that builds these two variants
  wraps the value in `Box::new`; matching on them is unchanged. Python, the
  CLI and `@elixcee/xlsx` are not affected.
- VBA: `Val` follows Excel (skips spaces/tabs inside the number, reads
  `&H`/`&O` and `1e3`/`1d3`); `Split` takes its Limit argument and returns
  an empty array for an empty string; bare `Rnd`, `MonthName`,
  `WeekdayName` and `DatePart` run.
- VBA: a table added after another table was renamed got a duplicate default
  name; `lo.Parent.Name` on a ListObject returned "".
- Formulas: `GROUPBY`/`PIVOTBY` sort groups ascending by default and accept
  an omitted sort or filter argument (it gave #VALUE!). `IFERROR`, `IFNA`,
  `MINVERSE`, `MMULT` and `EXPAND` spill with the right shape.
- Formulas: `FILTER` on a computed array (`=FILTER(SEQUENCE(4),SEQUENCE(4)>2)`)
  returned every value unfiltered; it filters now, and a row of flags as
  wide as the data picks columns (`=FILTER(A1:B6,{1,0})`, which gave
  #VALUE!). `MODE`, `MODE.SNGL` and `AGGREGATE(13, ...)` return #N/A when no
  value repeats (they returned the smallest value), count non-whole numbers
  and return tied modes in the order they first appear. `QUARTILE` and
  `AGGREGATE(17/19, ...)` truncate a fractional quart. `MUNIT`, and `INDEX` /
  `CHOOSEROWS` over computed arrays, spill with the right shape.
- Formulas: `WORKDAY.INTL` with the weekend mask `"1111111"` (no working
  day) hung; it is an error now, as in Excel. `EUROCONVERT` rounded to
  significant digits instead of the currency's decimal places
  (`=EUROCONVERT(100,"DEM","EUR")` gave 51; it gives 51.13).
- Formulas: a formula with a very long operator chain (`=1+1+...`, 100,000
  terms) crashed the process with a stack overflow; more than 4,096 operands
  (Excel's 8,192-character limit allows no more) is now a parse error.
- VBA: array parameters (`Sub S(arr() As Long)`) parse; `CCur`, `CVar`,
  `CLngLng`, `Atn`, `Sin`, `Cos` and `Tan` run; `Cells(r, c).End(xlDown)` /
  `End(xlToRight)` from an empty cell go to the next filled cell or the sheet
  edge (they returned the row above). `F().Prop` on a function result is an
  error instead of a crash.

## [1.0.21] - 2026-12-17

- `elixcee-wasm` 0.1.8 tracks `elixcee` 1.0.21 (3D references follow tab
  order). `elixcee-types` stays at 0.4.3. `@elixcee/xlsx` stays at 0.1.3.

Found by running elixcee over about 3,000 real-world workbooks
([compat/realworld](compat/realworld/README.md)): the test files of Apache
POI, calamine, xlrd, XlsxWriter, ClosedXML, ExcelDataReader, exceljs,
excelize and xlsx-populate, plus 63 Japanese and Taiwanese government
statistics files (e-Stat and others).

- Reading: XML parts that start with a UTF-8 byte order mark open. ClosedXML,
  EPPlus and the Open XML SDK write one; 203 of the corpus files failed with
  "non-whitespace text outside the root element".
- Reading and saving: OOXML `_xHHHH_` escapes are decoded (`_x000D_` is a
  carriage return in a cell) and control characters are written back as
  escapes. A `.xls` string holding a NUL produced a `.xlsx` that elixcee and
  openpyxl refused to reopen.
- Saving: Excel 2010+ conditional formats kept in `<extLst>` (icon sets, data
  bars as `<x14:conditionalFormatting>`) were copied to the top level of the
  worksheet, where their prefix is undeclared, so openpyxl and other strict
  readers rejected the saved file.
- Saving a Strict OOXML workbook keeps the namespace declarations that copied
  elements use (`<workbookView xr2:uid=...>`); the saved `workbook.xml` was
  not well-formed.
- `elixcee validate`: a hyperlink relationship whose target is a location in
  the workbook (`#Sheet2!A1`, as Excel writes shape hyperlinks) is no longer
  reported as a missing part.
- VBA: identifiers may use any letter, so `Sub 集計()` and `Dim 合計 As Long`
  parse (they failed with "expected identifier").
- VBA: `Global` module variables and constants, `Attribute X.VB_...` lines
  inside recorded macros, `Rnd([n])` and `Randomize [seed]` are supported.
- Formulas: a formula that refers to an empty cell (`=A1`) is 0, as in Excel,
  not blank.
- Formulas: `FLOOR.MATH`/`CEILING.MATH` honor the mode argument for negative
  numbers and ignore the sign of the significance; `FLOOR`/`CEILING` with a
  positive number and a negative significance are `#NUM!`.
- Formulas: `COUNTIF`/`COUNTIFS` with an array criterion
  (`SUM(COUNTIF(A:A, {"x","y"}))`) count each criterion; they counted none.
  `--(A1:A3)` negates every cell of the range, so `SUMPRODUCT(--(A1:A3))`
  works. `VALUE` passes errors and numbers through (`VALUE(#REF!)` is
  `#REF!`).

- Formulas: 3D references (`SUM(Jan:Mar!A1)`) through the Rust API and
  `@elixcee/xlsx` (WASM) sum the sheets between the two tabs. They sorted
  sheets by name instead, so with tabs Jan, Feb, Mar, Jun the sum covered
  Jan, Jun and Mar (8 instead of 6) with no error. New
  `formula::calculate_workbook_with_sheet_order` takes the tab order; the
  WASM bridge passes the workbook's own. `calculate_workbook` on a plain map
  has no tab order, so a span over several sheets is now `#REF!` there
  rather than a guess.
- Formulas: moving, inserting, copying or deleting a sheet recalculates 3D
  references in the VM (`move_sheet` left `SUM(Jan:Mar!A1)` at its old value).
  Python's dependency graph and cycle check also follow the tab order.
- Reader: `.xlsb` workbooks are read by elixcee's own binary-record reader
  instead of calamine, so they open in every build without the
  `legacy-formats` feature. Values and formulas (shared formulas included)
  match what calamine read; in addition, each cell keeps its real number
  format (calamine reduced dates to a generic code), merged ranges and the
  1904 date system are imported, an array formula stays on its top-left cell
  only (as in an `.xlsx`), and a formula with a token the decoder does not
  know keeps its cached value instead of getting wrong text.
- Formulas: `ROW()` and `COLUMN()` without an argument return the position
  of the cell holding the formula; they always returned 1. `ROW(A5)` on a
  second sheet during workbook recalculation returned 2000005; it returns 5.
- VBA: `Range("A1")`, `Cells(1, 2)`, `ActiveSheet` and `ThisWorkbook` can be
  passed straight to an object parameter (`Sub S(r As Range)` called as
  `S Range("B2")` raised "Object parameter requires an object variable").
- VBA: a Range held in a class field reads through (`t.Child.Address`,
  `t.Child.Value`); it silently gave an empty value.
- VBA: `WorksheetFunction`/`Application` functions accept arrays built in
  VBA (`Application.Min(Array(3, 9, 4))`, a 2-D `Dim a(1 To 2, 1 To 3)`);
  they raised "unsupported worksheet function argument".

- Compatibility metrics: `scripts/compat-metrics.py` turns the compat result
  files into four published rates (parse success, run completion, same
  result as Excel, Excel reopens saved files), plus how many runs skipped an
  unmodeled statement; CI prints them and `docs/compat-metrics.md` holds the
  current numbers.

- VBA: `Range.Validation` and `Range.FormatConditions` run instead of being
  skipped: `Validation.Add` / `.Delete` / `.Modify` and its message and
  alert properties, `FormatConditions.Add` (cell value, expression, text),
  `AddUniqueValues`, `AddTop10`, `AddAboveAverage`, `AddDatabar`,
  `AddColorScale`, `.Interior.Color` / `.Font.*` / `.StopIfTrue` on the new
  condition, `.Count`, `(i)` and `.Delete`. The rules are saved with the
  workbook. `With r.Validation` / `With r.FormatConditions.Add(...)` blocks
  work, and `.Delete` / `.ClearContents` inside any `With` block now run.
- VBA: `r.NumberFormat = ...` and formatting properties on a Range variable
  are applied (they were dropped). Other property writes on a Range
  variable or `With` range (`Borders.LineStyle`, `Locked`, ...) are now
  listed in the run's `skipped` report instead of being dropped silently.
- VBA: Excel tables (`ListObject`) can be created and edited from a macro:
  `ws.ListObjects.Add(xlSrcRange, ...).Name = "Sales"`,
  `ws.ListObjects("Sales")` / `(1)`, `lo.Name`, `lo.Range`,
  `lo.DataBodyRange`, `lo.HeaderRowRange`, `lo.ListRows.Add` (append),
  `lo.ListRows(i).Delete`, `lr.Range(1, 2).Value = ...`,
  `For Each lr In lo.ListRows`, `lo.ListColumns("Qty").Index` / `.Name` /
  `.DataBodyRange`, `lo.Resize`. Tables are saved with the workbook. Adding a
  row inside the table and totals rows report an error instead of running.
- VBA: `Range(...).Value = arr` with a `Dim`'d array or `Array(...)` now
  writes the elements into the cells (2-D arrays laid over the range, a 1-D
  array repeated on every row, `#N/A` past the array's edge). It used to
  write a placeholder into every cell.

- VBA: macros that work across workbooks run when the host passes the other
  workbooks in (CLI `--workbook data.xlsx`, Python `Vm.add_workbook(path)`,
  Rust `Vm::add_host_workbook_file`). `Workbooks.Open` finds a passed-in
  workbook by file name and never reads the file system; any other file is
  still blocked. Supported: `Set wb = Workbooks.Open(...)`, the statement form
  with `Filename:=`, `Workbooks("name")` / `Workbooks(i)`, `wb.Worksheets(...)`,
  `For Each ws In wb.Worksheets`, `With wb.Worksheets(...)`, `wb.Name`,
  `wb.Activate`, `wb.Close [SaveChanges:=False]`, `Workbooks.Count`,
  `ActiveWorkbook`, and `Copy` between workbooks. Opening a workbook activates
  it as in Excel; ThisWorkbook is active again at the end of the run. Other
  workbooks are never written back (`wb.Save`, `Close SaveChanges:=True`
  raise a SECURITY error); Python reads their cells with `Vm.workbook_cells`.
- VBA: `With ws.Range("A1:B2")`, `With wb.Worksheets("Data")` and other
  `With <variable>.<object>` targets work instead of running the body with
  no target.

## [1.0.20] - 2026-12-16

- `elixcee-wasm` 0.1.7 tracks `elixcee` 1.0.20. `elixcee-types` 0.4.3 carries
  the `parse_cell_addr` fix below. `@elixcee/xlsx` stays at 0.1.3 (no package
  changes in this release).

- VBA run: statements elixcee does not model are no longer skipped
  silently. Every run records them (reason, location, how often), the CLI
  prints a `warning:` line per statement on stderr and adds a `"skipped"`
  array to `--json` results, and Python exposes `Vm.skipped`. The new
  `--fail-on-unsupported` CLI flag / `Vm.fail_on_unsupported` (Rust and
  Python) stops the run instead with error `E1013 unsupported_construct`,
  which `On Error` handlers cannot swallow. Rust: `Vm::skipped_statements()`.
- `XlsxStreamWriter`: `Variant::Date` is written as a serial number with a
  `yyyy-mm-dd` date style, so Excel shows a date instead of `Date(46327)`;
  `Variant::Null` is skipped like `Empty` (#119).
- `XlsxStreamWriter::create_with(path, StreamOptions)`: sheet name (CJK
  names work), workbook default font (`Font::for_language("ja")` → Yu Gothic
  with the Japanese charset; zh-Hans, zh-Hant and ko too), per-column widths
  and number formats, and a header row that can be bold, frozen and
  autofiltered. `stream_writer::display_width` counts East Asian wide
  characters as 2 for sizing columns (#120).
- Formulas: approximate VLOOKUP/HLOOKUP/MATCH/LOOKUP order text and mixed
  columns the way Excel does, so `=VLOOKUP("c",A:B,2)` on a text column finds
  its row instead of #VALUE!, and an error in the lookup column is skipped.
  Array comparisons such as `FILTER(A:A,B:B>"m")` compare text too.
- VBA: `Optional ByVal x` / `Optional ByRef x` (the order VBA uses) now
  parse; they were a parse error. A Function's return value starts as its
  type's default, so `Total = Total + x` works and an unassigned `As Long`
  Function returns 0 (it raised "Undefined variable" / returned Empty).
  Class Subs accept Optional, ParamArray and named arguments.
- Formulas: COUNTIF/SUMIF/COUNTIFS/AVERAGEIF-style criteria accept a leading
  `=` (`"=3"`, `"=apple"`, `"="` for blanks) and compare text with `>`/`<`
  (`">b"`); these matched nothing before. Database functions (DSUM, DCOUNT,
  ...) read plain text criteria as "begins with", as Excel does. VBA's
  `WorksheetFunction.CountIf`/`SumIf` now use the same rules.
- VBA: `a Is b` compares object identity (only `Is Nothing` parsed before),
  and a Function returning an object can be passed straight to an object
  parameter (`Pick(1, 2, Build(9))` raised "Object parameter requires an
  object variable").
- Formulas: a LET name or LAMBDA argument bound to a range now stands for
  the range (`=LET(x,A1:A3,SUM(x))`, `=LAMBDA(x,ROWS(x))(A1:B3)`); it gave
  #VALUE!. Later LET bindings can use earlier names (`=LET(x,1,y,x+1,y)`).
- Spills: element-wise results (`=A1:A3*B1:B3`, `=IF(A1:A3>1,1,0)`), MAP,
  SCAN, BYROW and LET now spill down a column like their source; they spilled
  across a row.
- GROUPBY and PIVOTBY show grand totals when total_depth is omitted, as Excel
  does; an empty argument slot takes the default instead of #VALUE!.
- SEQUENCE, RANDARRAY, TAKE and DROP accept omitted arguments
  (`=SEQUENCE(,3)`, `=TAKE(A1:B6,,1)`).
- VBA: `Year`/`Month`/`Day`/`DateAdd`/`DateDiff` with a serial outside
  100-01-01..9999-12-31 raise Overflow, and `Space`/`String` with a huge
  count raise Overflow or Out of memory; they panicked.
- Workbook recalculation: a defined name passed to a called LAMBDA
  (`=LAMBDA(x,x+1)(Data)`) now resolves; it gave #NAME?.
- VBA: numeric literals in scientific notation (`1E+3`, `1.5E-2`, `2e3`)
  now parse; they were a parse error. A literal too large for a Double is
  an overflow error.
- Reader: a chart written with the default chart namespace (as openpyxl
  writes it) now reports its legend; it was always `legend: false`.
- ODS save wrote sheets in alphabetical order under their lowercased names
  (`second` before `sheet1`); it now keeps tab order and display names.
- VBA: `Application.Calculation = xlCalculationAutomatic` switched to
  manual mode, and `Range.Sort Order1:=xlDescending, Header:=xlYes` sorted
  ascending without a header, because the constants were matched
  case-sensitively. Common Excel constants (`xlAscending`, `xlDescending`,
  `xlYes`, `xlNo`, paste types, border edges and weights, format-condition
  operators, `xlA1`/`xlR1C1`, file formats) are now also defined as values,
  so they work in computed arguments.
- Formulas: `TREND` and `GROWTH` accept an omitted `known_x` (defaulting
  to `{1;2;3;…}`), `GROWTH` accepts zero or negative x values (only
  `known_y` must be positive), and with one x variable both spill in the
  shape of `new_x` (a column for column inputs) instead of a row.
  `SORTBY` on a single column spills down a column instead of across a row.
- VBA: `ws.Delete` on the active sheet (for example a sheet just made by
  `Worksheets.Add`) now deletes it and activates the neighbouring tab, as
  Excel does, instead of silently doing nothing; deleting the last sheet is
  an error. `Worksheets.Add` names new tabs `Sheet2`, `Sheet3`, … instead of
  `sheet2`.
- Formulas: `TEXT` with a date/time format and a value outside Excel's
  date range (below 0 or after 31-Dec-9999) returns `#VALUE!` instead of
  hanging or panicking on huge serials; `Range.Text` shows `########`.
- Saving refuses a queued drawing-shape geometry edit whose drawing part
  the source workbook lacks, like every other drawing edit, instead of
  silently dropping it.
- Formulas: `DURATION`, `MDURATION` and the `COUP*` functions no longer hang
  when the coupon schedule would start before 1900; they return `#NUM!`.
- Formulas: `INDIRECT` with text that isn't an address (for example `<a>1`)
  returns `#REF!` instead of panicking (`elixcee-types` `parse_cell_addr`
  now rejects non-letter columns).
- Formulas: `REPLACE` appends when the start is past the end of the text, and
  returns `#VALUE!` for a start below 1 or a negative length, instead of
  panicking.
- Formulas: `SEQUENCE` and `RANDARRAY` refuse results over the 10,000,000
  element limit instead of trying to allocate them.
- Formulas: `POISSON`/`POISSON.DIST` stay finite for large counts (they
  returned NaN past a few hundred, and the cumulative form was quadratic).
- Formulas: `PERCENTRANK`/`PERCENTRANK.INC` interpolate between values as
  Excel does, instead of failing when `x` isn't in the array.
- Formulas: `DATEDIF(..., "MD")` counts from the start day in the month
  before the end date, as Excel does (31-Mar to 1-Apr is 1, not 0).
- Tests: every function in the formula dispatch table is swept with a spread
  of bad and edge-case arguments; none may panic or hang.
- CJK: defined names, LET/LAMBDA parameters and table names written in
  Japanese, Chinese or Korean (`=SUM(金額)`) are parsed; they used to fail
  with `Unexpected character`.
- CJK: furigana (`<rPh>`) in the source shared-string table is kept when a
  save rebuilds the table.
- CJK: `ASC` converts voiced and small kana and Japanese punctuation
  (`ガッコウ` → `ｶﾞｯｺｳ`), `JIS`/`DBCS` converts half-width katakana and joins
  `ﾞ`/`ﾟ`; `LENB` and the other `…B` functions count half-width katakana as
  one byte; `LEN` and VBA `Len` count UTF-16 code units (`𠮷` is 2).
- CJK: `VALUE`, `NUMBERVALUE` and arithmetic accept full-width digits.
- `CHAR(128)`–`CHAR(159)` return Windows-1252 characters; `CHAR(130)` used
  to produce a control character that made the save fail.
- Number formats: `aaa`/`aaaa` Japanese weekdays, `G/標準`, `G/通用格式`,
  `G/표준`, `[DBNum1]`–`[DBNum3]` for plain numbers (千二百三十四,
  壱阡弐百参拾四, １２３４), `上午/下午`, `오전/오후`, and month, weekday and
  AM/PM names for `[$-411]`, `[$-804]`, `[$-404]` and `[$-412]` (and their
  `ja-JP`, `zh-CN`, `zh-TW`, `ko-KR` forms).
- VBA: `StrConv` supports `vbWide`, `vbNarrow`, `vbKatakana` and
  `vbHiragana`; `LenB` is available; `Format` handles date and time codes
  (`yyyy/mm/dd hh:nn`, `ggge年m月d日(aaa)`), `[DBNum]` codes and the named
  date formats (`Short Date`, `Long Date`, ...).
- CSV/TSV encodings: `elixcee convert` reads UTF-16 (BOM) and, with
  `legacy-formats`, Shift_JIS without an option, and takes `--encoding`
  (`shift_jis`/`cp932`, `gbk`/`cp936`, `big5`, `euc-kr`, ...) for reading and
  writing; `TextOptions` gains `encoding`. Python `read_csv`/`read_tsv`
  default to `encoding=None`, which reads UTF-16 (BOM), UTF-8 or else
  Shift_JIS; they used to fail on Shift_JIS files.
- Release CLI binaries are built with `legacy-formats`, so they read
  `.xls`/`.xlsb` and Shift_JIS/GBK/Big5/EUC-KR text like the Python wheel.
- Docs: [docs/cjk.md](docs/cjk.md) lists the Japanese, Chinese and Korean
  support and its gaps.
- Reader: the text of a shared string's phonetic (furigana) runs
  (`<rPh>`) is no longer appended to the value: `得意先` instead of
  `得意先トクイサキ` (#107). Inline strings concatenate all their rich-text
  runs and leave out `<rPh>` too.
- Reader: `.ods` date and time cells (`office:value-type="date"` /
  `"time"`) are read as serial numbers with a date or time number format,
  like the `.xlsx` and `.xls` readers (#108).
- Reader: cells and rows without an `r` attribute are placed by position,
  and a worksheet part whose name differs only in letter case from its
  relationship target (`Sheet1.xml` vs `sheet1.xml`) is found (#109).
- Rust: `reader::read_typed_values` / `read_sheet_typed_values` read each
  cell's number format, and `SheetValues::iter_typed` returns numbers shown
  as dates or times as `TypedValueRef::DateTime(ExcelDateTime)` (1900-system
  serial with `date()` and `time()`; the workbook's `date1904` flag is
  applied). `read_values` is unchanged (#110).
- Number formats: Japanese era names and years (`g`, `gg`, `ggg`, `e`,
  `ee`), `[$-ja-JP-x-gannen]` (元年), `[DBNum1]` kanji numerals in dates,
  and the locale prefixes `[$-411]` / `[$-1030411]`. `TEXT(43586,
  "ggge""年""m""月""d""日""")` gives `令和1年5月1日`. These formats, and the
  East Asian built-in date formats (ids 27–36, 50–58), count as dates (#110).
- Rust: `ReadOptions::limits` (`ReadLimits`) makes the ZIP entry and total
  sizes, XML element and attribute counts, cells per sheet and shared
  strings limits configurable; the defaults are unchanged (#111). Code that
  builds `ReadOptions` with a struct literal needs `..ReadOptions::default()`.
- Rust: `reader::rows::RowReader` streams one worksheet row by row in
  constant memory, with `max_rows`, `max_row_bytes`, `max_columns` and
  cancellation (`RowReaderOptions`). Python's `open_stream` now uses it, so
  it also handles rows and cells without `r` attributes (#111).
- Reader: the format is judged from the file's content, not only its
  extension. An `.xls` that is really an HTML table, an XML Spreadsheet 2003
  file or CSV/TSV text (UTF-8, UTF-16, or Shift_JIS with `legacy-formats`)
  is read as what it is. A password-protected workbook, an Excel 2.x–4.0
  (BIFF2–4) worksheet, an empty file, or a ZIP/OLE file that holds no
  workbook gets an error that says so (#112). Decrypting password-protected
  files is not supported.
- `legacy-formats` now also enables `encoding_rs` (already a dependency of
  calamine) to decode non-UTF-8 text files.
- `elixcee-wasm`: `WorkbookEditor.snapshot()` no longer shows a cell that an
  `undo()` or `abortTransaction()` removed after an earlier snapshot.
- Tests: more coverage for `validate`, the CLI, VBA object chains,
  `WorksheetFunction`, and the WASM bridge's read/calculate/diagnose/editor
  exports (a real workbook fixture built by
  `crates/elixcee-wasm/tests/fixtures/make_features.py`).
- Formulas: 3D references (`SUM(Jan:Mar!B2)`, `'Q1 Jan:Q1 Mar'!B2:B9`)
  parse and evaluate in workbook recalculation as one reference per sheet of
  the span, in the workbook's tab order. Outside an aggregate argument or
  with a missing end sheet they give `#REF!`. Renaming either end sheet
  updates the span. They previously failed to parse. `SHEET()` in workbook
  recalculation now also uses tab order.
- Python: `elixcee.csv` converts TSV as well as CSV. New `read_tsv`,
  `write_tsv`, `tsv_to_xlsx` and `xlsx_to_tsv`, and the CSV functions use a
  tab for `.tsv`/`.tab` paths when no `delimiter` is given.
- CLI: `elixcee convert <input> <output>` converts CSV/TSV to `.xlsx` and a
  workbook sheet (`.xlsx`/`.xlsm`/`.ods`) to CSV/TSV, with the same rules as
  `elixcee.csv` (`--sheet`, `--delimiter`, `--no-convert`, `--bom`). Also
  available to Rust callers as `elixcee::delimited`.

## [1.0.19] - 2026-12-11

- `elixcee-wasm` 0.1.6 tracks `elixcee` 1.0.19. `elixcee-types` stays at
  0.4.2 and `@elixcee/xlsx` at 0.1.3 (no package changes in this release).
- VBA: `Range(...)` accepts a computed address, not just a string literal:
  `Range("A" & n)`, `Range(addr)`, `Range(Cells(1, 1), Cells(n, 3))` and
  `Range("A1", "C3")`, everywhere a literal address worked (reads, writes,
  `Set`, `With`, `For Each`, `ClearContents`, `Copy Destination:=`, ...).
  A bare `Cells(r, c)` in an expression now reads its value.
- VBA: `Worksheets(i)` / `Sheets(name)` take any expression, including in
  `With Worksheets(i)`. A number now counts tabs left to right, as in
  Excel; it used to count sheets in alphabetical order.
- VBA: `For Each ws In Worksheets` (also `Sheets`, `ThisWorkbook.Worksheets`)
  visits every sheet in tab order.
- VBA: `Range.Find` with What, After, LookIn, LookAt, SearchOrder,
  SearchDirection and MatchCase (positional or `Name:=`), `*`/`?`/`~`
  wildcards, returning `Nothing` when there is no match; `FindNext` and
  `FindPrevious`. Works on `Range(...)`, Range variables, `Cells`,
  `Columns(n)`, `Rows(n)`, `ws.Range(...)` and `ws.Cells`, with
  `Set r = ...`. `Set r = Range("A:A")` and other whole-column/row
  references can now be held in a variable.
- VBA: `Offset`, `Resize`, `End`, `CurrentRegion`, `EntireRow`,
  `EntireColumn`, `Cells`, `Rows`, `Columns` and `UsedRange` chain on any
  Range, Range variable or `ws.Cells(...)` (for example
  `ws.Cells(ws.Rows.Count, "A").End(xlUp).Row`,
  `Set r = Range("A1").Offset(1)`, `For Each c In r.Resize(3)`).
  `Intersect(...)` returns a Range; `Union(...).Areas.Count` works.
- VBA: `Copy` with a positional destination, `Delete`/`Insert` with
  `Shift:=` (shifting whole rows or columns), `Cells.ClearContents`,
  `ws.Range(...).ClearContents`, and reading/writing `NumberFormat` on
  chained ranges. Clearing a whole sheet no longer walks every grid cell.
- VBA: `WorksheetFunction.X` calls any function in the formula engine
  (`VLookup`, `SumIfs`, `CountIfs`, ...). `Application.X` does the same but
  returns the error value instead of raising. `Application.Evaluate`,
  `Application.Run` and `Application.Wait` (no wait) are supported.
- VBA: `Worksheets.Add` honors `Before:=`/`After:=`, activates the new
  sheet, and supports `Worksheets.Add.Name = "X"`. `Workbooks.Count` is 1.
- VBA: new built-ins `Choose`, `Switch`, `Timer`, `IsError`, `StrReverse`;
  `v = d.Items` / `v = d.Keys` return arrays.
- VBA: sheet code names (`Sheet1.Range("A1")`, `shData.Cells(r, c)`,
  `With shData`, `Set ws = shData`, `ws.CodeName`) resolve to their
  worksheet, using the workbook's `codeName`s; `Worksheets.Add` assigns the
  next free `SheetN`. Code names are read from just the start of each
  worksheet part.
- VBA: inside `With`, `.Range(...)`/`.Cells(...)` can be read and chained
  (`.Cells(.Rows.Count, 1).End(xlUp).Row`, `x = .Range("A1").Value`).
- VBA: `InputBox` and `Application.InputBox` (`Type:=1/2/4`) are answered by
  the host (CLI `--input`, Rust `Vm::input_box_responses` /
  `Vm::input_box_handler`, Python `set_input_box_responses`); unanswered
  they return their Default, or `""` / `False`. `elixcee check` reports them
  as interactive calls.
- VBA: `Application.InputBox(..., Type:=8)` returns a Range from the
  answered reference (or the Default); Cancel raises "Object required".
- VBA: `ThisWorkbook.Path`, `.FullName` and `Application.PathSeparator`;
  `TypeName` reports `Worksheet`/`Range`/`Workbook`/`Collection`/
  `Dictionary` for object variables; `ws.Delete` works on sheet variables
  and code names.
- VBA: formatting is read and written from macros and saved: `Font.Bold`,
  `.Italic`, `.Underline`, `.Strikethrough`, `.Size`, `.Name`, `.Color`,
  `Interior.Color`, `HorizontalAlignment`, `VerticalAlignment`, `WrapText`,
  `ColumnWidth`, `RowHeight` and `Hidden`, including `With Range(...).Font`
  blocks and reads of the loaded file's styles. These writes used to be
  skipped. New `RGB`, `TimeValue`, `DateValue`, `vbRed`-style color and
  `xlCenter`-style alignment constants.
- VBA: `Selection` and `ActiveCell` follow `Range.Select`/`.Activate`
  (they used to read as empty); `For Each c In r` works on Range variables
  and `Selection`, also written on one line.
- VBA: `ListObjects.Count`; `Application.OnTime` runs the procedure after
  the macro finishes (earliest first, no waiting, at most 100 runs);
  `TypeName` of a class instance keeps the class name's case.
- VBA: `Dir` is available when the host allows one directory (CLI
  `--allow-dir`, Rust `Vm::allow_dir`, Python `allow_dir`), with wildcards,
  `vbDirectory`/`vbHidden` and the `Dir()` continuation. It stays a blocked
  external effect by default and is never available in WebAssembly.
- Performance: `save_workbook` builds worksheet XML in batches without the
  formatting machinery, orders cells with a counting sort, and compresses
  large worksheets (10,000+ cells) on a helper thread while their XML is
  generated. Saving a 1M-cell sheet takes about 240 ms instead of 540 ms.
  Worksheets now use Deflate level 3 (large) or 2 (other parts) instead of
  level 1, which with zlib-rs makes files about 40% smaller (8.4 MB to
  5.1 MB for 1M cells); large all-numeric sheets are compressed instead of
  stored.
- New Rust API `elixcee::stream_writer::XlsxStreamWriter`: a forward-only,
  single-sheet writer (`create`, `append_row`, `finish`/`finish_fast`) that
  compresses on a helper thread and keeps memory flat. Python
  `create_stream`/`create_stream_bounded` now use it: writing 1.1M cells
  takes 0.26 s instead of 2.6 s. The worksheet is now Deflate level 3
  (was the zip default) and cells are the same XML as before. Rows past
  Excel's 1,048,576-row or 16,384-column limit are now refused instead of
  producing a file Excel cannot open.
- New Rust API `elixcee::reader::read_values` (with `SheetValues`,
  `CellValueRef` and `read_sheet_values` for explicit limits): the
  values-only reader behind Python's `read_values`, 2.0× faster than
  calamine on 1M cells.
- Benchmarks: `compat/benchmarks/rust-native` compares elixcee with
  calamine, rust_xlsxwriter and umya-spreadsheet in Rust, and optionally
  Apache POI and FastExcel (`compat/benchmarks/jvm`) and SheetJS and ExcelJS
  (`compat/benchmarks/js`), and Sylvan.Data.Excel, SpreadCheetah,
  MiniExcel, EPPlus and ClosedXML (`compat/benchmarks/dotnet`);
  `compat/benchmarks/python_libraries.py` adds fastexcel, polars, pandas,
  rustpy-xlsxwriter and PyExcelerate. Results and their scope:
  [docs/benchmarks/fastest-2026-12-09.md](docs/benchmarks/fastest-2026-12-09.md).
- Saving: `A1#` and `@x` are written as Excel stores them
  (`_xlfn.ANCHORARRAY(A1)`, `_xlfn.SINGLE(x)`). A formula cell whose value is
  an unspilled array (`=SEQUENCE(3)` without `recalculate_all_with_spills`)
  was dropped from the saved sheet; its formula is now kept with the
  top-left value cached.
- Formulas: spill references (`A1#`, `Sheet2!B2#`, stored by Excel as
  `_xlfn.ANCHORARRAY`) evaluate to the anchor formula's array, including
  `ROWS`/`INDEX` shapes and across sheets; `#REF!` when the anchor has no
  formula. The `@` implicit-intersection prefix now parses (as `SINGLE`, which
  also accepts ranges). Both shift correctly on row/column inserts.
- Formulas: `INDIRECT` resolves sheet-qualified text (`INDIRECT("Data!A2")`,
  `'My Data'!B1`) during workbook recalculation and reads unqualified text
  from the formula's own sheet. It previously aborted the recalculation (and
  read the first sheet for unqualified text on other sheets). Unknown sheets
  and unparseable text now give `#REF!`. INDIRECT formulas are evaluated after
  the rest of the graph, like Excel's volatile pass.
- Formulas: `BYROW`/`BYCOL` pass each row/column to the lambda as one array
  argument (multi-column ranges used to fail with "expected at most 1 args"),
  walk array constants and computed arrays (`BYROW({1,2;3,4},...)` returned a
  single value), and report their vertical/horizontal shape to `INDEX` and
  spills.
- Saving: formulas using functions added after Excel 2007 (XLOOKUP, IFS,
  TEXTJOIN, UNIQUE, ...) are written with Excel's `_xlfn.` prefix
  (`_xlfn._xlws.` for FILTER/SORT, `_xlpm.` for LET/LAMBDA parameters), in
  cells, conditional formatting and data validation. They previously opened
  in Excel as `#NAME?` until re-entered. Already-prefixed formulas are kept.
- Formulas: whole-column and whole-row references (`A:A`, `$B:$D`, `2:5`,
  `Sheet2!A:C`) now parse and evaluate; they are evaluated over the used
  part of the sheet, so `SUM(A:A)` doesn't touch a million empty cells,
  while `ROWS`/`COLUMNS` and the reference argument of `INDEX`/`OFFSET`
  still see the full grid. Row/column inserts and deletes keep the `A:A`
  shape (`SUM(A:A)` becomes `SUM(B:B)`), and renaming a sheet now rewrites
  defined names such as `OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),1)`
  instead of dropping them.
- Formulas: `TEXT` now implements Excel number-format codes instead of a few
  hard-coded patterns. Previously `TEXT(1234567.891,"#,##0.00")` returned
  `1234567.89`, currency, negative and zero sections were ignored,
  `"hh:mm"` printed `hh`, and `0.0E+00` printed a plain number. Supported:
  up to four sections with `[>n]` conditions, `0 # ?`, grouping and `,`
  scaling, `%`, scientific, fractions, quoted/escaped literals, `_x`,
  `[$€-407]`, `@`, `General`, dates, times, `AM/PM`, elapsed `[h]`/`[m]`/`[s]`
  and fractional seconds (en-US names). Rounding is half away from zero after
  15 significant digits, so `TEXT(1.005,"0.00")` is `1.01` as in Excel.
- Formulas: a formula that can't use its inputs (`="a"+1`, `=1/"x"`,
  `=-A1` on text, an unsupported argument shape) now evaluates to `#VALUE!`
  in its own cell, as in Excel. Previously the evaluation error aborted the
  whole recalculation (`Vm::recalculate_all`, `formula::calculate_workbook`)
  and made `set_cell_formula` refuse the edit. Syntax errors are still
  reported. `<`/`<=`/`>`/`>=` now use Excel's ordering (numbers < text <
  logicals, text case-insensitive, blank as 0/""/FALSE) instead of failing
  on text, and unary minus accepts numeric text and booleans (`-"3"`, `-TRUE`).
- Formulas: the exponent operator (`^`, left-associative, `-2^2` is 4),
  postfix percent (`10%`), repeated unary signs (`--A1`), scientific
  notation, error literals (`#N/A`, `#REF!`, ...), array constants
  (`{1,2;3,4}`, also as the table of `VLOOKUP`/`HLOOKUP`), and the
  `_xlfn.`/`_xlws.`/`_xlpm.` prefixes Excel writes into XLSX files now parse
  and evaluate. Previously such formulas failed to parse, so loaded workbooks
  kept stale cached values and `set_cell_formula` rejected them. Ranges are
  now arrays inside operators and `IF` (`SUMPRODUCT((A1:A5>2)*A1:A5)`,
  `MAX(IF(A1:A5<4,A1:A5))`, `SUM(A1:A3^2)`), and `POWER` follows Excel's
  error rules (`0^0` is `#NUM!`). A formula containing `#REF!` is now also
  shifted by later row/column inserts and deletes. These forms are encoded
  with the existing public `FormulaExpr`/`BinOpKind` variants (`^` as
  `POWER(...)`, `%` as `/100`), so the AST enums are unchanged.
- Row/column insert and delete now check Excel's grid limits before changing
  anything. An insert that would push a value, formula, cell format, comment,
  hyperlink, merge or table past row 1,048,576 or column `XFD` fails (Excel's
  "would push non-empty cells off the end of the worksheet"), instead of
  saving cells such as `XFE1` into the XLSX. Numeric and string indexes past
  the grid (`Rows(1048577)`, `Columns(16385)`, `Rows("1048577")`) and delete
  bands running off the sheet are rejected. Inserts that only push empty
  lines off now clamp edge-spanning column widths/styles, formula ranges and
  rules at the edge, and a single reference pushed off becomes `#REF!`.
  Python `insert_rows`/`insert_cols`/`delete_rows`/`delete_cols` also refuse
  a VBA-protected sheet. A fractional VBA `Rows(n)`/`Columns(n)` index is now
  rounded like Excel instead of truncated.
- Docs: FUNCTIONS.md "VBA at a glance" answers "will my macro run?" with
  the idioms that run, those that don't yet and what to write instead, and
  what is blocked on purpose. It no longer lists `Validation.Add`, `FormatConditions.Add`,
  `AddComment`, `Hyperlinks.Add`, `ListObjects.Add`, `Borders`, `AutoFit` and
  `Merge` as running; they are skipped and reported by `elixcee check`.
- Docs: the CLI agent contract documents `--input`, `--allow-dir` and the
  `I1003` (`file_system_access`) check diagnostic.

## [1.0.18] - 2026-12-09

- `elixcee-wasm` 0.1.5 tracks `elixcee` 1.0.18. `elixcee-types` stays at
  0.4.2 and `@elixcee/xlsx` at 0.1.3 (no package changes in this release).
- Dependencies: calamine 0.39 and serde_json 1.0.157 (RUSTSEC-2026-0628,
  RUSTSEC-2026-0649/0650/0659). Unknown calamine error kinds now read as `#N/A`.
- VBA: more row/column Delete/Insert forms now work instead of being silently
  ignored or rejected (follow-up to #7/#8): `Rows(n).EntireRow.Delete`,
  `Columns(n).EntireColumn.Insert`, string specs (`Rows("2:4")`, `Columns("B")`,
  `Columns("B:D")`), whole-line addresses (`Range("A:C").Delete`,
  `Range("2:3").Insert`), and sheet-qualified forms (`Sheets("x").Rows(n).Delete`,
  `ActiveSheet.Columns("B").Delete`, `Sheets("x").Range("A2").EntireRow.Delete`).
  A sheet-qualified edit on a missing sheet, or a spec on the wrong axis
  (`Rows("A:B")`), is an error.

## [@elixcee/xlsx 0.1.3] - 2026-11-30

- `@elixcee/xlsx` 0.1.3 (npm only; the Rust crates and Python package are unchanged).
- `@elixcee/xlsx`: `write`/`writeFile` now prints a one-time `console.warn` when a
  1904-date-system workbook contains Dates that `sheet_add_aoa`/`sheet_add_json`/
  `table_to_sheet` converted to 1900-system serials (no `cellDates: true`). Output is
  unchanged (SheetJS-compatible); the README documents passing `{ cellDates: true }`.

## [1.0.17] - 2026-11-29

- `elixcee-wasm` 0.1.4 tracks `elixcee` 1.0.17. `elixcee-types` stays at
  0.4.2 and `@elixcee/xlsx` at 0.1.2 (no package changes in this release).
- VBA: added `AscW` and `ChrW`.
- Excel for Mac oracle: after an AppleScript error, a VBA case is retried once
  on a fresh copy of the host workbook. Rerun results for 2026-11-29 are
  recorded: 353 of 387 semantics cases now match Excel, up from 345.
  The remaining differences are listed in
  docs/measurements/excel-mac-vba-oracle-2026-11-28.md.
- Excel for Mac oracle: `runner.py vba` runs VBA scenarios in real Excel
  and in elixcee and compares their outcomes (cells written, and the VBA error
  number). A host workbook holding `vba/OracleBootstrap.bas` injects each
  case into its own project and traps runtime errors in the injected module,
  so a failing case no longer stops in the VBE debugger. The default cases are
  the 386 in `compat/vba-semantics`. Each one is also checked against that
  suite's documented answer. `probes/vba-extra.json` adds 32 cases for date,
  `Format`, `StrComp` and other built-ins that the suite does not cover yet.
  First run on Excel for Mac 16.108: 345 of 386 semantics cases match elixcee.
  The mismatches and the missing built-ins are listed in
  docs/measurements/excel-mac-vba-oracle-2026-11-28.md.
- VBA fixes found by the Excel for Mac oracle:
  - `Left`/`Right` with a negative length, `Mid` with a start below 1, and
    `InStr` with a start below 1 now raise error 5 instead of returning a value.
  - `0 / 0` raises Overflow (error 6), as Excel does; other divisions by zero
    still raise error 11.
  - `Abs(Null)` returns Null instead of raising error 94, and writing Null to a
    cell clears it.
  - `"34" + "6"` concatenates two strings (`"346"`) instead of adding them.
  - `Replace` honours its start, count and compare arguments.
  - `Format` with `#,##0.00` no longer prints `1,234.0.50`, and a trailing `%`
    multiplies by 100 (`Format(0.125, "0.0%")` is `12.5%`).
  - Date literals (`#2020-01-02#`) are dates, not arithmetic.
- New VBA built-ins: the `Like` operator, `DateSerial`, `TimeSerial`,
  `DateAdd`, `DateDiff`, `Year`, `Month`, `Day`, `Hour`, `Minute`, `Second`,
  `Weekday`, `CDate`, `IsDate`, `InStrRev`, `StrComp`, `StrConv`, `Space`,
  `String`, `Hex`, `Oct`, `Exp`, `Log` and `CVErr`, plus the
  `vbTextCompare`, `vbProperCase`, `vbSunday` and `xlErr*` constants.

## [1.0.16] - 2026-11-29

- `elixcee-types` 0.4.2 carries the serial-60 (fictitious 1900-02-29) date
  fix, and `elixcee-wasm` 0.1.3 tracks `elixcee` 1.0.16. `@elixcee/xlsx` stays
  at 0.1.2 (no package changes in this release).
- Added `elixcee.read_values(path, sheet=None)`, a values-only reader that
  returns one worksheet as a list of row lists without building an editable
  workbook. It returns exactly what `load_workbook(...).get_range(...)` does
  over the used range from `A1`, and on a 1.1M-cell sheet it reads about 3×
  faster than python-calamine and about 7× faster than `load_workbook` +
  `get_range`. Plain worksheet XML is scanned directly; unusual markup
  (namespace prefixes, rich inline text, CDATA, comments, ...) goes through
  the full reader, so values and errors stay the same.
- `load_workbook` + `get_range` on xlsx/xlsm is about 2× faster (1.1M cells:
  1.70 s to about 0.8 s, level with python-calamine). Plain `<sheetData>` is
  read with the same byte scanner as `read_values` (other markup still goes
  through the full reader), cells go straight into the workbook's cell map
  with no intermediate map, and a `get_range` that covers the whole used area
  builds its rows in one pass. Values, styles, formulas and errors are
  unchanged.
- Large worksheet parts are now decompressed into a buffer sized from the
  ZIP entry's (already validated) declared size instead of a growing one.
- Added `elixcee.csv` (`read_csv`, `write_csv`, `csv_to_xlsx`, `xlsx_to_csv`)
  for CSV import and export with no extra dependency. Plain decimal numbers
  become numbers; codes with leading zeros, long digit strings, exponents and
  `+` prefixes stay text, and a cell starting with `=` stays literal text, so
  importing a CSV never runs a formula. Writing outputs dates in ISO form and
  errors as their Excel text.
- Added reading of legacy `.xls` (BIFF8) and binary `.xlsb` workbooks behind
  the optional `legacy-formats` cargo feature (backed by `calamine`; enabled in
  the Python wheel). `elixcee.load_workbook("old.xls")`, `Vm.load_xlsx` and the
  CLI read cell values, formulas, dates (with a date number format), error
  values, merged ranges (`.xls`) and hidden sheets, and saving writes a normal
  `.xlsx`. Styles, charts, images and VBA from legacy files are not imported.
  Default Rust builds without the feature reject these files with a clear error.
- Added `elixcee validate <file> [--json]` and `elixcee.validate(path)`:
  structural checks for the problems that make Excel offer to repair a file
  (content types, relationships, malformed XML, sheet names and ids, defined
  names, worksheet element order, row/cell order, shared-string and style
  indexes, overlapping merges and tables, invalid table names). Findings carry
  a severity, part, stable code and message; the CLI exits 1 on errors. Files
  written by Excel, openpyxl, XlsxWriter and elixcee check clean. See
  docs/validate.md.
- VBA procedure calls written without `Call` (`Fill 5`, `Fill 1, "x"`,
  `Fill row:=2`) now run the Sub or Function. They were parsed as an
  unsupported statement and silently skipped, reported only as info I1002.
  A bare name that is not a procedure of the program (`Beep`, `DoEvents`)
  is still skipped and reported as before, and `Shell ...` is still blocked.
  `obj.Method` with no arguments now calls a class method the same way as
  `obj.Method()`; on a non-object it stays a no-op, and `ThisWorkbook.Save`
  / `.Close` stay blocked.
- VBA calls may now leave positional arguments empty (`Call F(1, , 3)`,
  `x = F(, 2)`): the empty slot binds the parameter's Optional default, as
  with a named-argument call.
- `For Each` now accepts any array expression as its source, such as
  `For Each v In Array(1, 2, 3)`, `In Split(s, ",")` or `In arr(0)`.
- Raised the reader's per-part XML limits from 1,000,000 elements / 2,000,000
  attributes to 16,000,000 / 32,000,000. The old element limit stopped loads at
  roughly 450,000 cells per sheet, below the documented 5,000,000-cell sheet
  limit, so elixcee could not read back a 100,000 × 11 sheet it had written.
  The ZIP size, ratio and work-budget limits are unchanged.
- Added `elixcee.pandas.read_excel` and `elixcee.pandas.to_excel`, drop-in
  versions of `pd.read_excel` and `DataFrame.to_excel` that need neither
  openpyxl nor xlsxwriter. They cover `sheet_name` (position, name, list or
  all), `header`, `index_col`, `usecols`, `skiprows`, `nrows`, `index`,
  `startrow`/`startcol`, `na_rep`, `freeze_panes`, several sheets in one file,
  MultiIndex, dates, and `recalculate=True` to compute formulas on read. CI
  compares the results with pandas' openpyxl engine. See
  [docs/pandas.md](docs/pandas.md).
- Added `Vm.add_image(image, cell="A1", width=None, height=None,
  description=None)` and `elixcee.openpyxl.Image` / `ws.add_image(img,
  anchor)`: inserts a PNG, JPEG or GIF (path, bytes or file object) anchored
  at a cell, at its own pixel size or resized (one dimension keeps the aspect
  ratio). A sheet without a drawing gets a new drawing part; a sheet that has
  one (charts, pictures) gets the pictures appended, keeping what is there.
  Anchors move with row/column inserts and deletes made before the save. CI
  reads the output back with openpyxl. Not yet checked with the Excel reopen
  oracle.
- Added `Vm.add_conditional_format(sqref, kind, ...)` and
  `Vm.clear_conditional_formats()`: cell-value comparisons, formula
  (expression) rules, text rules, duplicate/unique, top/bottom N or percent,
  above/below average, 2- and 3-color scales and data bars, with font color,
  fill, bold, italic and underline. Each styled rule gets a new `<dxf>`
  appended to `xl/styles.xml`, so the loaded file's own rules and their
  `dxfId`s are kept byte for byte. CI reads the output back with openpyxl. Not
  yet checked with the Excel reopen oracle.
- Fixed VBA procedure-local variables leaking between procedures. The VM
  kept every local in one shared map and only saved and restored parameter
  names, so a callee's `Dim` variables were visible to its caller (and the
  reverse), kept their values across calls, and a callee's `For i` loop
  overwrote the caller's `i`. Each call now gets its own local frame; ByRef
  arguments still write through to the caller, `Static` locals still persist,
  and recursion keeps one frame per activation.
- Fixed `Public` standard-module variables not being visible from other
  modules, and module-level `Private` variables and constants not being found
  from a module whose `Attribute VB_Name` is not all lowercase.
- Fixed dotted type names (`As Scripting.Dictionary`) being truncated to
  `scripting` for module-level variables, parameters and return types, so
  such variables are now treated as objects.
- Fixed a VBA `For` counter after the loop: it is now one step past the end
  value (`For i = 1 To 3` leaves `i = 4`), and an assignment to the counter
  inside the body now moves the loop, as in VBA.

- Fixed VBA `Optional` parameters declared without a default
  (`Optional x As Variant`, `Optional n As Long`, `Optional c As Collection`)
  failing with "missing required argument" when omitted. An omitted argument
  now binds `Missing` (so `IsMissing` is True) for Variant, the type's zero
  value for scalar types, and `Nothing` for object types, as in VBA. This
  applies to Subs, Functions, class methods and properties.
- Fixed VBA `For Each` over a Variant array (a `ParamArray`, the result of
  `Split`/`Array`, or a `Dim arr(...)` array) failing with "'x' is Nothing —
  Set was never called". Arrays are now iterated in VBA's storage order, with
  the first subscript varying fastest for multi-dimensional arrays.
- Excel for Mac oracle: reopen cases for area and pie chart creation and
  for a created chart with a second series (`add_chart_series`). Excel for
  Mac 16.108 reopened all 18 cases without a repair prompt.
- Fixed `XLOOKUP`/`XMATCH` approximate match (`match_mode` -1/1) failing
  with "Cannot convert ... to a number" for text keys; text now compares
  case-insensitively with text, and values of another type are skipped as in
  Excel. With `search_mode` -1 the last of several equally close values is
  returned, as in Excel, instead of the first.
- Fixed dynamic-array spills over a plain range (`UNIQUE(A1:B3)`,
  `SORT`, `SORTBY`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `VSTACK`,
  `HSTACK`) being written across a single row: spill planning evaluated the
  range as a scalar, failed, and fell back to a 1×N shape. They now spill in
  the same rectangle as Excel.
- Fixed `UNIQUE` reading its optional arguments in the wrong order. Excel's
  signature is `UNIQUE(array, [by_col], [exactly_once])`; the second argument
  was treated as `exactly_once` and the third as `by_col`. One-dimensional
  `UNIQUE` now also honours `exactly_once`.
- Fixed chart data-label edits (`set_chart_data_labels_show_*`, `_position`,
  `_number_format`, `_separator`) writing schema-invalid XML: the `show*`
  flags were written as attributes on `<c:dLbls>` (which defines none) while
  the existing `<c:showVal val="0"/>`-style children stayed in effect, the
  separator was written as a `val` attribute instead of element text, and new
  `dLblPos`/`numFmt` children were appended after the flags. All edits now
  replace or insert the child element in ECMA-376 `Group_DLbls` order and
  leave per-point `<c:dLbl>` overrides untouched.
- Excel for Mac oracle runner: probes that Excel's AppleScript entry leaves
  as `#NAME?` (`MAXIFS`, `XMATCH`, `TEXTJOIN`, `SEQUENCE`, ...) are retried
  through an XLSX file that Excel recalculates on open. Reopen cases can now
  call the authoring APIs (`set_freeze_panes`, `set_row_height`,
  `set_column_width`, `set_hyperlink`, `set_comment`, ...), and five new
  cases cover layout, hyperlink and comment creation on Excel-authored
  fixtures.
- Excel for Mac rerun (elixcee 9e068d6): 15 of 15 edited fixtures reopen
  without a repair prompt, including the five layout, hyperlink and comment
  creation cases. The XLSX-file entry gave no new formula comparisons: this
  Excel build returns `#NAME?` for `MAXIFS`, `MINIFS`, `XMATCH`, `TEXTJOIN`
  and `SEQUENCE` in a file too. The runner now treats probes that wrap such a
  function (`COUNT(SEQUENCE(3))`) as not comparable on that path as well.
- First valid Excel for Mac oracle results (Excel 16.108): 30 of 30 comparable
  formula probes match, and 10 of 10 edited fixtures reopen without a repair
  prompt, including line, bar and line+bar charts created with `add_chart`.
  `charts` and `drawings` now have `excel_reopen: supported` in the feature
  matrix, citing those results. See
  `docs/measurements/excel-mac-oracle-2026-11-28.md`.
- Charts created with `add_chart` made Excel for Mac offer to repair the file.
  Three likely causes are fixed together: a number cache wrote an empty
  `<c:v/>` for a blank or text cell (Excel omits that point), the chart's
  frame had an empty `<xdr:xfrm/>`, and the chart pointed at another chart's
  `style1.xml`/`colors1.xml` (which a workbook without an Excel-made chart
  does not have). Edited series caches skip blank and, in number caches,
  non-numeric cells too.
- Fixed Excel's fictitious 1900-02-29 (serial 60). `DATE(1900,2,29)` returned
  61 instead of 60, and `DAY(60)`/`MONTH(60)` returned 1/3 instead of 29/2.
  Found by the Excel for Mac oracle. In Python, serial 60 comes back as the
  text `"1900-02-29"`, because `datetime.date` cannot hold it; it used to come
  back as `datetime.date(1900, 3, 1)`, the same as serial 61.
- Excel for Mac oracle runner, third round: workbooks open through
  `open -a` so Excel's sandbox does not ask for file access, and a formula
  probe that calls a function Excel's AppleScript entry does not register
  (`SEQUENCE`, `XMATCH`, ...) is `ORACLE_FAILURE` even when the `#NAME?` is
  hidden inside another function.
- Excel for Mac oracle runner, second round of fixes from a real run: the
  formula script had an unescaped `""` that AppleScript could not compile,
  reopen copies now live under the checkout (Excel's sandbox prompted for
  file access on temporary files), and only a dialog that reads as a repair
  prompt counts as `EXCEL_REPAIR_REQUIRED`. Other dialogs are dismissed and
  recorded as `ORACLE_FAILURE`.
- `compat/benchmarks/equal_workbook_speed.py` can compare several elixcee
  binaries in one run (`--binary LABEL=PATH`, repeatable), records peak RSS
  per arm, and lists arms more than 5% slower than the first. Added the
  v1.0.12 to v1.0.15 comparison in
  `docs/measurements/release-speed-1.0.12-1.0.15-2026-11-28.md`: no
  consistent slowdown on this host, and v1.0.15 uses 1.2 to 1.8 MiB less peak
  memory on the 10000×10 fixture.
- Added cell notes: `Vm.set_comment(cell, text, author=...)`,
  `remove_comment`, `get_comment` and `comments()`, plus `cell.comment` /
  `Comment` in `elixcee.openpyxl`. A sheet without notes gets new
  `xl/commentsN.xml` and VML parts; on a sheet that already has notes only the
  edited cells change and every other note (including rich text and form
  controls in the same VML drawing) is kept as is, unlike openpyxl, which
  rewrites them all. `copy_sheet` now carries notes to the copy, and
  `Range.Clear` removes them from the saved file. Not yet checked with the Excel
  reopen oracle.
- Fixed: a loaded workbook whose worksheet relationships use package-absolute
  targets (`/xl/...`, as openpyxl writes them) lost its `<legacyDrawing>` on
  save, which detached existing notes from their boxes.
- Added `elixcee.openpyxl`, an openpyxl-style object API (`Workbook`,
  `load_workbook`, `ws["A1"].value`, `ws.append`, `iter_rows(values_only=True)`,
  `freeze_panes`, `column_dimensions`, merges, row/column insertion, dates) over
  `Vm`, so many openpyxl scripts move over by changing one import. Formulas are
  written from `"=..."` strings and can be recalculated with `wb.calculate()`.
  CI checks it against real openpyxl output when openpyxl is installed. See
  [docs/openpyxl-migration.md](docs/openpyxl-migration.md).
- Added `Vm.sheet_titles()`: sheet names in tab order with their original
  casing. `sheet_names()` keeps returning sorted lowercase lookup keys.
- Added `Vm.set_freeze_panes`/`freeze_panes`, `Vm.set_row_height`, and
  `Vm.set_column_width` (number, `"B"`, or `"B:D"`), the openpyxl
  `freeze_panes`/`row_dimensions`/`column_dimensions` equivalents. Freezing a
  loaded sheet keeps its zoom and tab selection.
- Added `Vm.set_hyperlink(cell, url=... | location=..., tooltip=...)` and
  `Vm.remove_hyperlink`. External URLs are written as `TargetMode="External"`
  worksheet relationships with fresh ids; existing links in a loaded file are
  kept unless their range covers an edited cell. These new layout and hyperlink
  outputs have not yet been run through the Excel reopen oracle.
- The writer no longer emits overlapping `<col>` ranges when a hidden or styled
  column sits inside a wider width range; Excel treats overlapping ranges as
  corruption. Overlaps are split into disjoint ranges.
- `elixcee.pyi` now declares 30 methods that were implemented but invisible to
  IDEs and type checkers: `set_style`, `set_number_format`, row/column styles,
  `copy_style`, `create_table`/`edit_table`, data validation, autofilter and
  table filters, `set_sheet_named_range`, `set_budgets`, and
  `StreamWriter.abort`. The stub no longer declares a `Vm.named_ranges`
  attribute that never existed, and `add_chart` shows its real defaults.
  `tests/python/test_stub_parity.py` now fails CI when the stub and the
  compiled module disagree on names, parameters, or defaults.
- The migration guide's Python example used Rust method names
  (`set_cell_value`, `recalculate_all`); it now uses `set_cell`/`recalculate`.
- Fixed chart creation on a worksheet that already has a Drawing. After
  `add_chart`, the saved worksheet dropped its `<drawing r:id>` element, so
  Excel showed none of that Drawing's charts or images, old or new. The new
  chart part is now counted as a surviving relationship target.
- Added `compat/oracle-excel-mac/runner.py`, a shared Excel for Mac oracle
  runner. Each Excel call has a deadline; a hung call kills and relaunches
  Excel, the case is recorded as `TIMEOUT`, and the run continues. It runs the
  47 published formula observations as data (`formula`) and reopens edited
  Excel-authored fixtures, including created charts, to detect repair prompts
  (`reopen`). CI tests it against a fake Excel and validates committed results.
- Fixed the Excel for Mac runner after its first real run (Excel 16.108). The
  formula command no longer reads cells that hold error values, decodes date
  results, and retries a failed group one probe at a time. The reopen command
  lists sheets by index, closes workbooks on failure, and refuses to run
  without Accessibility access, which repair-prompt detection needs.
- `scripts/check-ooxml-feature-matrix.py` now requires an `excel_reopen`
  status other than `unverified`/`rejected` to cite reopen results through
  `excel_reopen_evidence`, and CI now runs it.

## [1.0.15] - 2026-11-28

- CLI release assets now also include `elixcee-x86_64-macos` and
  `elixcee-aarch64-linux`, a `SHA256SUMS` file, and GitHub build-provenance
  attestations (`gh attestation verify <file> -R kent-tokyo/elixcee`).
- `elixcee-wasm` 0.1.2 tracks `elixcee` 1.0.15 and its upgraded `zip`
  dependency.
- Upgraded `zip` 7 → 9 and `calamine` 0.36 → 0.38 to clear RustSec advisories
  published after 1.0.14 (RUSTSEC-2026-0367/0368/0369/0429/0545/0546/0547/0548
  for `zip`, RUSTSEC-2026-0436 for calamine's CFB/OLE2 parser). zip 9 makes
  entry-name decoding fallible; the reader now reports such a failure as an
  error instead of continuing.
- Prepared `@elixcee/xlsx` 0.1.2. Reading now exposes
  `Workbook.WBProps.date1904`, and writing preserves the 1904 date system:
  `workbook.xml` keeps `date1904="1"` and date cells are serialized with the
  1904 epoch. Covered by an openpyxl-authored round trip now run in CI.
- Added `scripts/check-published.py`. CI compares every README, docs, OOXML
  matrix, and packaging version claim with the root `Cargo.toml` version, and
  checks that `@elixcee/xlsx` agrees with its lockfile and this changelog.
  A new `verify-published` workflow polls the GitHub Release assets, PyPI
  files, and npm after a release tag; crates.io is checked on manual runs
  because its publication is itself manual.

## [1.0.14] - 2026-10-03

- Disabled Rust debuginfo stripping for macOS Python wheels so extension modules
  remain loadable on macOS 27 as well as earlier supported macOS releases.
- Published `@elixcee/xlsx` 0.1.1 and added the documented SheetJS-compatible
  `XLSX.utils` and `XLSX.SSF` namespaces while retaining named utility exports.
- Published the independently versioned `@elixcee/xlsx` 0.1.0 browser/Node
  package as its first public npm release, including public package metadata,
  packed-consumer checks, browser exports, license notices, and WASM runtime.
- Added `StreamReader.termination_reason`, `limit_reached`, and `rows_read`.
  A `max_rows` boundary now looks one row ahead so exact EOF remains distinct
  from confirmed truncation. Streaming also accepts `ReadCancellation` and
  records cancellation, timeout, read, and internal failures before raising.
- Reject scalar value and formula writes outside Excel's 1-based worksheet
  grid. Formula writes now also honor worksheet protection, matching value
  writes and VBA mutation semantics.
- Updated deterministic CLI black-box fixtures for the additive
  `termination_class` field and restored the strict Clippy gate.
- Replaced the vulnerable npm-registry `xlsx@0.18.5` compatibility oracle with
  the official SheetJS 0.20.3 CDN tarball and refreshed the development
  lockfile to remove known npm audit findings. This remains a private test-only
  dependency and is not shipped by `@elixcee/xlsx`.
- Aligned the JavaScript compatibility layer with SheetJS 0.20.3 for dense
  `!data` worksheets, `sheet_new`, date and CSV conversion, workbook sheet-name
  validation, array-formula ranges, and dense XLSX writing. The refreshed
  differential corpus now covers the expanded public API and writer paths.
- Regenerated the fuzz lockfile against elixcee 1.0.14 and the current parser
  dependency graph so nightly fuzz builds no longer use stale release metadata.

## [1.0.13] - 2026-09-29

- Fixed a UTF-8 boundary panic when an XML entity was followed by multibyte text
  in an inline-string cell. The reader now searches the bounded entity window as
  bytes, while slicing the decoded entity only at a valid character boundary.
- Added `elixcee.InternalError` for internal panics from workbook loading,
  macro diagnosis, and streaming reads. A stream worker now sends an explicit
  end marker; an unexpected worker exit is reported instead of silently
  truncating the row stream.

- VBA `IsObject` now distinguishes declared object variables holding
  `Nothing` from `Empty`, `Null`, and scalar variables without collapsing the
  object state into a scalar value.
- VBA object arrays now expose their declared `LBound`/`UBound` and return
  `True` from `IsArray`. Uninitialized elements preserve `Nothing` through
  `Set` and `ReDim Preserve`; member access still raises the existing object
  not-set error.
- VBA user-defined procedure calls now re-apply declared scalar type coercion
  during `ByRef` write-back, including array elements. Integer-width checks are
  therefore enforced after the callee changes a typed argument, instead of
  silently restoring an untyped `Variant` value.
- Typed VBA boundaries now preserve whole-day `Date` variants, quantize
  `Currency` values to four decimal places, and reject `Null` when a declared
  `String` parameter would otherwise erase the distinction by converting it to
  an empty string. Fractional Date/time storage remains an explicit follow-up.
- VBA `ByRef` binding now writes back local UDT fields, nested UDT fields, and
  fields of UDT array elements through the same caller-side alias boundary.
  Module-level UDT fields now use an explicit module-scope target and preserve
  their owner across procedure calls. Module-level UDT array elements now use
  the same scoped path. Complex object/property lvalues remain outside this
  increment. Direct field assignment for module-level UDT arrays is also
  supported, so initialization and subsequent ByRef calls share one storage.
- Typed argument conversion failures now populate the structured
  `ArgumentFailure` evidence with the procedure, parameter, position, and
  conversion detail instead of exposing only an unstructured runtime string.
- Scalar class Property lvalues passed to `ByRef` now round-trip through
  `Property Get`, the callee, and `Property Let`, preserving the headless
  object-model boundary without treating the property as a UDT field.
- VBA `ByRef` binding now writes back local UDT fields, nested UDT fields, and
  fields of UDT array elements through the same caller-side alias boundary.
  Module-level UDT and complex object/property lvalues remain outside this
  increment.
- VBA binder now preserves omitted Optional parameters in the middle of a
  named call, keeping their default value and `IsMissing` state distinct from
  `Empty`. OptionalByRef literals are accepted as non-write-back temporaries;
  explicit ByRef lvalue rejection remains unchanged. The same behavior now
  covers user-defined Functions and class Property Get index arguments; named
  parameter matching is case-insensitive. Property Get now also accepts
  omitted trailing or named Optional index arguments and preserves `IsMissing`.
  Property Let/Set index binding now applies the same optional-argument
  normalization while keeping the final assigned value/object separate.
  Object-returning Property Get uses the same normalization and object type
  checks, and scalar ByRef index arguments now write back from the getter to
  the caller. Class Function scalar ByRef, Optional, and named arguments now use
  the same alias, default, and `IsMissing` paths. Property Let now writes back a
  ByRef value argument from both indexed-property and no-index
  `object.Property = expression` paths. Object-return class Functions now use
  the same Optional, named-argument, `IsMissing`, and scalar ByRef write-back
  paths. Object-return class Functions now also preserve object ByRef identity
  when the callee replaces the reference. Property Set now writes back a ByRef object value when the property
  replaces the caller's object reference. Standard-module Subs with object
  parameters now use the same object-aware binder, and nested calls synchronize
  only the current ByRef frame so same-named outer parameters are preserved.
  Standard-module Variant-return Functions now bind object parameters through
  the same identity-preserving path.
  Standard-module Functions now also support object returns through the
  `Set result = Make(...)` path while preserving Collection default members.
  Class Subs now preserve the same
  object ByRef identity when the callee assigns a new object reference.
- Python `Vm` execution now exposes additive `last_termination_class`, using
  the same stable categories as CLI for `run`, event dispatch, and
  `run_and_save` while preserving the existing Python exception types.
- The local VBA workflow runner now verifies and records `termination_class`
  for both successful and expected-error CLI cases, in addition to checking
  the detailed error kind.
- V8 adds a measurement-only native `benchmark_vba_vm` binary and records a
  parse/I/O-excluded 10,000-row VM baseline with p50/p95 and raw samples.
- V6 records a local Python wheel self-check across all six workflow cases:
  five successful `run_and_save` outputs report `success`, while the failure
  boundary reports `runtime_error` and preserves its existing output.
- `test-workbook` now supports bounded range assertions for scalar values and
  stored formula presence/absence, with the existing error assertion preserved.
- Added a standard-library-only regression self-check for the V7a XLSM provenance boundary. It automatically verifies the embedded `vbaProject.bin`, in-package source, separately supplied `.bas`, the OOXML-side `codeName`/VBA relationship, unresolved module identity, no-execution status, and rejection above the expanded-size limit.
- V4a workflow runner now verifies declared `formulas_absent` cells from saved worksheet XML, so Value2 matrix transfer tests assert both values and formula removal after publication.
- V4a workflow coverage now also verifies declared `formulas_present` cells, distinguishing calculated-value transfer from source-formula retention.
- CLI V5b failure-injection coverage now runs 100 failed jobs, verifies each existing output remains byte-identical, and confirms a subsequent independent job succeeds without state contamination.
- CLI V5c adds `run --cancel-file` for host/CI cancellation and covers 100 preexisting-cancel cases without publishing output.
- Python V5c coverage adds 100 canceled `Vm.run_and_save` cases, checking destination and caller VM isolation plus an independent follow-up VM.
- Writer V5c now checks cancellation at each streamed XML write boundary and cleans the temporary output through a Drop guard on all failed save paths.
- V6 workflow validation now supports a local expected-error case without changing the external `not_measured` oracle class, covering runtime-error classification and output preservation.
- V6 local workflow runner now supports a reproducible JSON report with manifest/workbook/source/binary hashes, local result classes, output hashes, and failures kept separate from external oracle measurement.
- V6 workflow reports now include the bounded CLI trace event count and digest without copying trace values into the report.
- V8 adds a dependency-free local VBA workflow wall-time benchmark with p50/p95, output stability, and explicit separation from RSS and Excel/xlflow measurements.
- V8 local measurement now optionally records child-process RSS with an explicit
  `ps`-polling caveat; the macOS arm64 baseline is documented separately from
  non-RSS wall-time measurements and from external Excel/xlflow comparison.
- V8 local workflow benchmarks now perform five configurable warmup runs by
  default and exclude them from reported p50/p95 samples.
- V8 adds a reproducible VBA-free equal-workbook measurement across 17 cells,
  1,000×10, and 10,000×10 fixtures. The current local p50 ratios versus
  openpyxl are 2.04×, 6.58×, and 9.88× respectively; this is not an
  Excel/xlflow or VBA speed claim.
- V8 regression confirmation against the v1.0.11 tag is mixed: the current
  build is faster on 1,000×10, but the 17-cell p95 regressed by 22.4% and the
  10,000×10 p50 by 5.5%. The performance gate remains open pending diagnosis.
- V8 hot-path follow-up avoids repeated VM cancellation-field lookup during
  ordinary saves while preserving cancellation semantics. Against clean
  v1.0.12, the 10-round confirmation's largest observed p95 delta was +4.9%,
  below the local 10% investigation threshold. Three-OS and external oracle
  gates remain pending.
- V6 CLI JSON now exposes an additive `termination_class` field for stable
  success, runtime-error, timeout, cancellation, policy, setup, parse, and I/O
  classification without message parsing.
- VBA: extend headless `Cells.Find` with the Excel-facing `MatchCase` named
  argument. The default remains case-insensitive; `MatchCase:=True` performs
  an exact text match. Parser, static-check, runtime, and regression coverage
  were added without introducing GUI or COM dependencies.
- Python: make `Vm.run_and_save` execute on an isolated VM fork and publish the
  fork only after macro execution, recalculation, and atomic save all succeed.
  A failed batch now preserves both the destination and the reusable caller VM.
- Writer: validate the closed temporary ZIP and required OOXML root parts before
  atomic publication. This is a structural safety gate, not a full Excel oracle.
- Python: expose `Vm.set_cancellation(ReadCancellation | None)` so hosts can
  cancel VBA execution and recalculation cooperatively from another thread.
- Writer: honor the same cancellation flag before starting a save and again
  immediately before atomic publish, cleaning the temporary output when canceled.
- CLI: add an end-to-end regression covering VBA execution, formula recalculation,
  JSON cell projection, and XLSX output from one headless job.
- CLI: add a failure-path regression proving that a runtime error after an
  earlier cell write leaves an existing output file unchanged.
- Compatibility corpus: align the Transfer workflow with the declared Sheet1
  fixture and execute it through the CLI integration test; oracle measurement
  remains explicitly `not_measured`.
- Compatibility corpus: add a dependency-free local runner for all declared
  workflows, keeping local self-checks separate from Excel/xlflow measurement.
- Compatibility corpus: add a Sort/AutoFilter/Find workflow fixture that
  verifies a representative headless table-processing path through the CLI.
- VBA: assign a rectangular `Range.Value`/`Value2` array in row-major order,
  while rejecting shape mismatches before mutating the destination. Scalar
  range fill behavior remains unchanged and formula text is cleared by value
  assignment as expected.
- Compatibility corpus: add a module-level Collection/Dictionary alias
  workflow that verifies cross-procedure identity through the headless CLI.
- Compatibility corpus: add a Value2 matrix workflow covering formula-result,
  empty-cell, and row-major range transfer through save and readback.
- VBA: preserve Empty and Excel Error variants during rectangular `Value2`
  array transfer, with regression coverage for the mixed-value case.
- Parser: accept `Cells(row, col).Value2` on the same value-writing path as
  `.Value`, covering the scalar syntax used by headless workbook macros.
- CLI: use the verified save boundary so successful runs publish only after
  the generated workbook passes an elixcee reader roundtrip.
- CLI: cover save-to-directory failure injection and verify that the existing
  output directory remains untouched.
- Trace: expose redaction-safe `recalculate_*` and `save_*` phase boundaries
  in CLI JSON, including save failures, while keeping workbook values out.
- Compatibility corpus: make the local workflow runner read published XLSX
  values back with the Python standard library, so output validation covers
  the save boundary as well as the CLI JSON response.
- CI: run the V0 workflow manifest validator and local release-binary
  self-check in the `compat-vba` job.
- Planning: add scoped V0–V9 phases for headless workbook VBA processing, with
  argument semantics first and a pinned xlflow/Excel comparison protocol.
  This updates priorities and acceptance criteria, not runtime capabilities.
- VBA: retain explicit `ByRef`/`ByVal` parameter metadata and write back scalar
  variables for explicit `ByRef` calls in user-defined Subs and Functions.
- VBA: add partial `Optional` defaults and trailing `ParamArray` binding for
  user-defined Subs and Functions, including compile-time variable-arity checks.
  Add call-frame `IsMissing` observation without conflating it with `Empty`.
  Add named-argument binding for user-defined Subs and Functions.
  Add scalar write-back for implicit `ByRef` variable arguments while retaining
  literal/expression compatibility. Strict `Missing` Variant representation,
  arrays, and objects remain pending.
  Preserve scalar ByRef aliasing during a call: when the same caller variable is
  passed to multiple ByRef parameters, statement-boundary synchronization makes
  both parameters observe the shared storage instead of applying stale final
  copies. Nested/property/array-element alias cases remain pending.
  Basic one- and multi-dimensional VBA array elements can now participate in
  user-defined Sub/Function `ByRef` calls and are written back to the caller,
  including when the callee is in another loaded module.
  Class-module Sub calls now use the same basic ByRef scalar/array-element
  write-back path. Property Get/Let/Set index arguments now use the same
  basic path; Property value-argument ByRef remains a separate follow-up.
  Add `get_range_formulas` to inspect stored formula text separately from
  calculated values, including formula removal after a raw range replacement.
  Standard-module object aliases now resolve through the shared object lookup,
  so `Set alias = moduleCollection` preserves Collection identity.
  The same identity regression is covered for module-level
  `Scripting.Dictionary` aliases.
  Parse and load module-level `Const` declarations into an immutable,
  module-scoped constant table. Declared scalar types are coerced at load time,
  constants can be read by procedures, and assignment attempts fail instead
  of mutating a normal runtime variable. Module variables remain pending.
  Add explicit `Option Compare Binary` and `Option Compare Text` handling for
  VBA string operators; modules without a declaration retain the legacy
  case-insensitive compatibility profile. Class-module scoping and worksheet
  formula comparison remain separate pending work.
  Add standard-module scalar variables with typed default values, shared
  procedure visibility, and persistence across repeated entrypoint calls.
  Fixed-dimension and dynamic module arrays now support bounds-aware read/write,
  `LBound`/`UBound`, `ReDim Preserve`, and `Erase`. Complex object declarations
  and initializer expressions remain pending.
  Add basic standard-module object declarations for `Worksheet`, `Range`, and
  `Collection`, including `Nothing` initialization, `Set`, persistence, and
  worksheet/range qualification. Module-level Collection references are also
  retained as GC roots across procedure calls. Object initializer expressions,
  object arrays, and complete object semantics remain pending.
  `Scripting.Dictionary` declarations in standard modules now use the same
  VM-local adapter without enabling external COM access.
  Dictionary `With` blocks now resolve `Add`, `Count`, and `Item` against the
  same persistent module object.
  `Debug.Assert` is retained as a statement with an explicit headless
  `ignore` (default) or `error` VM policy, exposed through Python and CLI
  `--debug-assert`; no VBE/GUI break is attempted.
  Add a dependency-free XLSM provenance auditor that distinguishes preserved
  `vbaProject.bin` from separately supplied VBA source without executing it.
  Add procedure-local `Static` declarations with persistent values across
  repeated calls, while keeping their storage separate from ordinary locals.
  The supported boundary covers scalar and existing array declaration forms;
  class/static scope composition and full VBA initialization semantics remain
  pending.
- VBA: coerce scalar `Integer`/`Long`, floating-point, `String`, and `Boolean`
  arguments at user-defined Sub/Function call boundaries. Date, Currency,
  object, array, and full overflow semantics remain pending; `Byte`/`Integer`/
  `Long` declared ranges now reject out-of-range values.
- VBA conversion boundaries: add `CByte` and reject post-rounding values
  outside the `Byte`, `Integer`, or `Long` range while preserving VBA's
  half-to-even conversion behavior.
- VBA scope metadata: retain `Option Explicit` in the parsed `Program` while
  preserving the legacy implicit-variable execution profile. The strict
  diagnose profile now rejects basic undeclared reads and assignment targets
  before execution;
  module/static declarations and complex object/array declaration analysis
  remain pending.
- VBA diagnostics: retain `Debug.Print` as VM output separate from MsgBox and
  stdout, with bounded record/byte storage and an explicit truncation marker.
  The `diagnose` JSON contract exposes non-empty records as `debug_output`.
  Argument binding failures also expose procedure, parameter, and one-based
  position evidence as `argument_failure`.
  Uncaught runtime failures now expose structured `Err` fields as
  `error_evidence` in the diagnose JSON contract, including `Err.Raise`
  source and help metadata when supplied.
  The same optional `error_evidence` object is now included by the CLI
  `--json` runtime-error path when structured VBA error state is available.
  Add an opt-in, bounded, redaction-safe VM/Python trace with execution ID, source
  hash, procedure/span, entry/exit, statement, cell-change, and failure
  events. Trace values are never recorded and the default remains disabled.
  The CLI now exposes the same facility with `--trace <execution-id>` and
  emits trace records in successful `--json` results with a stable source
  bundle identity.
  Runtime and recalculation failures in CLI `--json` now include the same trace
  field when `--trace` is enabled; trace remains omitted when disabled.
  Dictionary Item assignment now updates an existing key or adds a new key,
  preserving the VM-local CompareMode and capacity guard.
  Range `.Value2` now follows the existing scalar/2D `.Value` path for VBA
  reads and writes, including preservation of Excel error variants.
  Collection and Dictionary key iteration now have regression coverage for
  mutation during iteration and retain the start-of-iteration snapshot.
  Dictionary key normalization now keeps numeric and string keys distinct;
  text CompareMode remains limited to string keys.
  `For Each value In dictionary.Items` now iterates a value snapshot while
  retaining object identity for object-valued entries.
  Add Python `Vm.run_and_save` as an explicit headless batch boundary: execute a
  macro, recalculate (including spills), and save atomically only after success.
  Execution/recalculation failures do not publish a partial destination; batch
  validation, cancellation, and failure-injection coverage remain pending.
  The CLI run path now also recalculates formulas and dynamic-array spills
  before producing JSON or publishing `--output`, keeping observed and saved
  workbook state aligned.
  Add a host-owned cooperative cancellation flag to the VM. Loop execution and
  formula recalculation now stop with a typed `CANCELED` result, and the CLI
  signal watcher remains active through VBA execution and recalculation instead
  of only covering workbook loading. Python cancellation handles and
  save-phase cancellation remain pending.
  Debug.Assert policy, call-site diagnostics, and execution trace identity
  remain pending.

## [1.0.12] - 2026-09-12

- Maintenance: split Playground sheet rendering into visible-window, row,
  column, cell-style, input-control, app-template, and keyboard-binding helpers
  without changing the interaction contract.
- Maintenance: split JavaScript worksheet XML row/cell generation into a
  dedicated `buildSheetDataXml` helper and remove the unused theme generator.
- Quality: apply Rust formatting and resolve the four Clippy warnings found in
  the reader refactor. The library compile check, Clippy, and 166 formula
  evaluation tests pass; the full all-target workspace test remains dependent
  on available disk space on the development host.
- Chart compatibility: emit the OOXML-standard `showCatName` data-label
  attribute for category labels while preserving the Python API name.
- G2 measurement: reproduce the multi-chart/bar Excel recovery warning with
  the current generator output; Excel compatibility remains unverified.

- Documentation: shorten the English, Japanese, and Simplified Chinese README
  development sections and direct contributors to the roadmap and changelog.
- Documentation: refresh the current-version markers in the function coverage
  reference and align the private WASM crate's workspace dependency metadata
  with elixcee 1.0.11. Historical measurement records retain their original
  versions and dates.

## [1.0.11] - 2026-09-11

- Release metadata: bump the Rust/Python package and current documentation
  references to 1.0.11, including the README badges, support contract,
  roadmap, feature matrix, and publication workflow default.

## [1.0.10] - 2026-09-11

- CI/package metadata: restore the exact workspace-versus-root version check
  for the independently published `elixcee-types` crate and align the root
  dependency pin with `elixcee-types` 0.4.1. The published-source hash check
  is not run in ordinary CI, so feature branches are not blocked by a release
  bookkeeping gate.
- Formula dirty propagation: index range dependencies by source worksheet so
  a changed cell does not inspect ranges belonging to unrelated sheets. The
  existing formula and cross-sheet value-parity tests remain green; the
  current 1,000-formula cross-sheet calibration is retained as a negative
  result because graph rebuild cost still dominates that case.
- Performance follow-up: use ZIP `Stored` only for large, dense numeric
  worksheets; large text/mixed worksheets continue to use Deflate level 1 so
  the throughput optimization does not cause avoidable package expansion.
  Added a regression test for the compression-selection boundary.
- Performance follow-up: reduce large-workbook load overhead by making A1
  parsing allocation-free, skipping empty formula-map lookups and absent
  optional-feature rescans, and lazily loading worksheet code names for event
  dispatch. Add a packed-coordinate worksheet sort key and record the 1.05x
  target measurements in `docs/measurements/performance-105-2026-09-11.md`.

## [1.0.9] - 2026-09-11

- Snapshot BUILD: add opt-in Python `Vm.snapshot(include_dependencies=True)`
  projection for deterministic, bounded syntax-level cell and range dependency
  edges. Existing snapshot output is unchanged.
- Snapshot BUILD: include bounded `dependency_diagnostics` and
  `has_formula_cycle` fields when dependency projection is enabled, covering
  formula parse failures, unresolved worksheet references, and cycle detection.
- Diagnostic corpus BUILD: add a versioned five-class manifest covering range/
  paste, hidden visibility, protection, formula results, and VBA resolution;
  validate its expected machine-readable outcomes and redistribution boundary.
- Diagnostic corpus execution: add an allowlisted offline runner that executes
  all five manifest cases and emits a deterministic JSON summary without
  accepting arbitrary shell commands from the manifest.
- Diagnostic corpus measurement: add a host-and-manifest-bound runner recording
  corpus hash, runtime revision, wall time, and RSS, with an explicit boundary
  against cross-library and Excel-oracle performance claims.
- Formula oracle: add a fixed HyperFormula 3.4.0 probe for dynamic arrays and
  XIRR, with the oracle version and license mode recorded in the output.
- Diagnostic artifacts: add deterministic synthetic XLSX, VBA source, and
  expected-JSON bundles for all five diagnostic corpus classes.
- Snapshot BUILD: add bounded deterministic `input_candidates` and
  `output_candidates` alongside dependency edges and diagnostics when the
  Python snapshot dependency projection is explicitly enabled.
- CI guidance: add a reproducible `diagnose-workbook` workflow, failure-artifact
  triage rules, and a redistributable diagnostic-corpus contract. This documents
  the supported diagnostic surface; it does not expand the VBA or Excel oracle.
- Chart BUILD: add creation of line/bar/area/pie charts in an existing Drawing,
  including bounded additional category/value series, and document that this is
  not yet an Excel-compatibility guarantee.
- Chart compatibility: correct generated title and bar-series XML candidates,
  but retain the Excel recovery warning for the complete multi-chart/bar smoke
  case. The line-chart-only reopen smoke test passes on macOS Excel; no chart
  Excel-reopen status is promoted in the feature matrix.
- Compatibility boundary: Pivot cache refresh-on-load, field-caption and
  worksheet-source edits remain limited BUILD features; cache regeneration and
  recalculation are not implemented. External links remain preserve/reject/drop
  safety paths; external-reference formula evaluation and Excel oracle
  calibration remain unverified.

The entries below are released in 1.0.9.

## [1.0.8] - 2026-09-10

- Chart XML maintenance: centralize generated and inserted chart-title rendering so chart creation, chart-title edits, and axis-title edits use the same XML-escaped rich-text shape. Add regression coverage for special-character escaping and the compatible title structure.

## [1.0.7] - 2026-09-10

- Formula compatibility: expand `INDIRECT` to bounded A1 ranges and absolute R1C1 references (`a1=FALSE`), and expand `OFFSET` using the source range dimensions plus bounded `height`/`width`. Both now feed aggregate and spill consumers as row-major arrays. Relative R1C1, sheet-qualified/external references, and Excel-oracle validation remain outside the current contract.
- Documentation: synchronize the English, Japanese, and Simplified Chinese README/quick-start/tutorial/playground guidance with the headless workbook-editing, formula-recalculation, VBA, and language-switching browser workflows. The JavaScript/WASM package remains private and unpublished.
- Split `UNICHAR`/`UNICODE` from their `CHAR`/`CODE` aliases so Unicode scalar code points are handled correctly, and added `#VALUE!` boundaries for surrogates and empty strings.
- `INDEX` in bounded reference form now accepts a fourth argument `area_num=1`; union references and other areas are safely rejected with `#REF!`, with regression tests.
- `CHOOSE` now returns a worksheet-range choice as a bounded array (spill) instead of evaluating it as a scalar.
- `CHOOSE` now accepts a bounded array such as `SEQUENCE` as `index_num` and returns the selection for each index as an array. An invalid index stops with `#VALUE!`.
- `IF` now evaluates a bounded-array condition element by element and broadcasts scalar or same-length array branches (spill). Lazy evaluation of scalar conditions is kept.
- `IFS` also supports bounded-array conditions with broadcasting of scalar or same-length array branches, selecting the first true condition per element.
- With an array index, `CHOOSE` now keeps per-element errors instead of promoting them to the whole array early, so `IFERROR`/`IFNA` can replace them element by element.

- Documentation/playground: make the GitHub Pages quick-start guidance switch between English, Japanese, and Simplified Chinese in one page instead of showing translations side by side.
- Formula coverage: extend `TEXTSPLIT` to accept dynamic-array row and column delimiters, with deterministic earliest-match splitting and longest-delimiter tie-breaking.
- Formula compatibility: allow an empty column delimiter when a row delimiter is supplied, producing the documented single-column split.
- Formula coverage: extend bounded `GROUPBY` to composite multi-column row keys, preserving key columns and appending the reducer result.
- Formula coverage: allow bounded `GROUPBY` reducers to be `LAMBDA(values, ...)`, passing each group's value array through the existing lambda evaluator.
- Formula coverage: extend bounded `GROUPBY` reducers to multiple `LAMBDA` reducers and two-argument lambdas receiving the group subset plus the column-wide value set.
- Formula coverage: extend `LINEST` and `LOGEST` to bounded multi-column `known_x` regression with coefficient reversal, intercept/constant handling, statistics rows, and singular-matrix validation.
- Formula coverage: extend `TREND` and `GROWTH` to bounded multi-column `known_x`/`new_x` prediction using the shared least-squares and log-linear regression path.
- Formula compatibility: preserve the vertical spill shape of `FREQUENCY` results in VM recalculation instead of treating the flat count vector as a horizontal array.
- Formula compatibility: preserve the vertical spill shape of `MODE.MULT` results in VM recalculation.
- Formula compatibility: treat a database criteria range containing only its header row as an all-records criteria branch for `DGET` and database aggregators.
- Formula compatibility: make `AGGREGATE` honor options 0–7 for nested aggregate exclusion and error propagation, while documenting the remaining hidden-row metadata boundary.
- Formula compatibility: make `SUBTOTAL` ignore nested `SUBTOTAL`/`AGGREGATE` references and propagate worksheet errors across function numbers 1–11 and 101–111.
- Formula compatibility: validate rectangular range-shape equality in `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `MAXIFS`, and `MINIFS` instead of silently truncating mismatched criteria ranges.
- Formula compatibility: add `WEEKDAY` return types 11–17 for Monday-through-Sunday week starts.
- Formula compatibility: validate `NETWORKDAYS.INTL`/`WORKDAY.INTL` weekend codes as integers or seven-character `0`/`1` masks, with custom-mask regressions.
- Formula compatibility: normalize `DATE` month/day overflow and underflow, and apply Excel's 0–99 year mapping.
- Formula coverage: extend bounded `DATEVALUE` parsing to dot-separated, English month-name, and ISO date-time strings, sharing `DATE` normalization.
- Formula compatibility: extend bounded `TIMEVALUE` parsing to 24-hour and AM/PM text, with explicit hour/minute/second validation.
- Formula compatibility: require integer `return_type` values for `WEEKDAY` and `WEEKNUM` instead of silently truncating fractional modes.
- Formula coverage: add a deterministic offline `TRANSLATE` identity mode for matching language tags while keeping cross-language translation fail-closed.
- Formula coverage: extend bounded `GROUPBY` composite-key sorting to field-vector sort orders such as `VSTACK(1,-1)`.
- Formula compatibility: make `SORTBY` honor multiple sort-by arrays for 1D data with lexicographic key ordering, matching its existing 2D path.
- Formula coverage: add bounded `GROUPBY` field-header modes and leading/trailing grand totals, including totals after filter selection.
- Formula coverage: extend bounded `PIVOTBY` to multiple value columns, repeating each column field header and reducing each value column independently.
- Formula coverage: connect bounded `PIVOTBY` filter arrays and ascending/descending row and column key sorting through its optional arguments.
- Formula coverage: add bounded `PIVOTBY` row and column grand totals for total depths 0, 1, and -1, including multiple value columns.
- Formula coverage: accept bounded multi-column `PIVOTBY` row and column fields as composite keys, and preserve their key columns in the spill output and shape inference.
- Formula compatibility: honor explicit `PIVOTBY` `field_headers=0` by omitting the generated header row and matching the reduced spill shape.
- Formula coverage: accept bounded `PIVOTBY` field-vector sort orders for lexicographic ordering of composite row and column keys.
- Formula coverage: accept bounded horizontal reducer vectors such as `HSTACK(SUM,AVERAGE)` in `PIVOTBY`, expanding each reducer across every value column and preserving spill shape.
- Formula coverage: add bounded vertical `PIVOTBY` reducer vectors such as `VSTACK(SUM,AVERAGE)`, laying out each aggregation on its own result row and updating spill shape inference.
- Formula compatibility: allow scalar `PIVOTBY` row and column sort orders to target aggregated value columns after the field columns, including descending row-total and column-total regressions.
- Formula coverage: add bounded `PIVOTBY` row subtotals for composite row fields with `row_total_depth=2/-2`, including leading/trailing placement and VM spill-row shape inference.
- Formula coverage: add bounded `PIVOTBY` column subtotals for composite column fields with `col_total_depth=2/-2`, including subtotal columns, top/bottom total rows, rectangular padding, and VM spill-width inference.
- Formula coverage: connect bounded `PIVOTBY` `relative_to` modes 0–4 to `PERCENTOF`, covering column, row, grand, parent-column, and parent-row denominators.
- Formula compatibility: add bounded automatic `PIVOTBY` header inference for the unambiguous text-header/numeric-second-row pattern, with VM spill-shape parity and legacy no-header preservation.
- Formula coverage: support bounded `PIVOTBY` reducer vectors containing multiple `LAMBDA` reducers and two-argument reducers that receive the matching subset and `relative_to` denominator set.
- Formula coverage: extend bounded `GROUPBY` to multiple value columns, applying the selected reducer independently to each value column and preserving the wider spill shape.
- Formula coverage: add bounded `GROUPBY total_depth=2` trailing subtotals for composite row fields, including one subtotal per parent key and a final grand total across multiple value columns.
- Formula coverage: add bounded `GROUPBY total_depth=-2` leading subtotals and grand total placement, including interleaved parent-key input regression coverage.
- Formula coverage: accept bounded horizontal reducer vectors such as `HSTACK(SUM,AVERAGE)` in `GROUPBY`, expanding each reducer across every values column.
- Formula coverage: implement `scan_by_column` traversal for `TOCOL` and `TOROW`, including strict `ignore` mode validation for bounded 2D ranges.
- Formula compatibility: complete the bounded `TEXTBEFORE`/`TEXTAFTER` optional modes for empty delimiters, `match_end`, strict mode values, and `if_not_found` fallbacks.
- Formula compatibility: propagate bounded `VSTACK`/`HSTACK` row-major shapes into `TOCOL`/`TOROW`, so column-major scans remain correct for composed dynamic arrays.
- Formula compatibility: recover the 2D spill footprint of `TEXTSPLIT` from its row delimiters when the flat result is rectangular, preserving dependent-cell placement.
- Formula coverage: add bounded worksheet-grid `GETPIVOTDATA` lookup for visible field/item values and Grand Total, failing closed for external-cache and unrecognized PivotTable layouts.
- Formula coverage: add a deterministic, offline `DETECTLANGUAGE` subset with conservative `#N/A` handling for ambiguous text; Microsoft Translation Services is not invoked.
- Formula coverage: add zero-argument `TRUE()` and `FALSE()` logical constant functions alongside the existing literal form.
- Formula coverage: add database product, sample/population standard deviation, and sample/population variance formulas using the shared criteria engine.
- Formula coverage: add `MODE.SNGL`, `TRIMMEAN`, `SKEW`, and `KURT` statistical summary formulas with domain and sample-estimator regression tests.
- Formula coverage: add `RANK.EQ`, `RANK.AVG`, and `SKEW.P` coverage for tied ranks, ordering, and population skewness.
- Formula coverage: add array-returning `FREQUENCY` with inclusive bins and an overflow bucket.
- Formula coverage: add `PROB` weighted probability aggregation with inclusive limits and probability validation.
- Formula coverage: add `BINOM.INV` inverse cumulative binomial coverage.
- Formula coverage: add `F.DIST.2T` two-tailed F-distribution probability coverage.
- Formula coverage: add complex-number construction and inspection formulas `COMPLEX`, `IMREAL`, `IMAGINARY`, and `IMABS`.
- Formula coverage: add `IMARGUMENT` complex phase extraction with origin validation.
- Formula coverage: add `IMLOG2` complex base-2 logarithm coverage.
- Formula coverage: add `SERIESSUM` power-series evaluation and `ISREF` reference detection.
- Formula coverage: add discounted-security formulas `DISC` and `YIELDDISC`.
- Formula coverage: add the localized `BAHTTEXT` number-to-Thai-Baht formatter.
- Formula coverage: add coupon schedule functions `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, and `COUPPCD`.
- Formula coverage: add maturity-security functions `INTRATE`, `PRICEMAT`, and `YIELDMAT`.
- Formula coverage: add bond duration functions `DURATION` and `MDURATION`.
- Formula coverage: add coupon-bond `PRICE` and `YIELD` with clean-price and accrued-interest handling.
- Formula coverage: add the maturity accrued-interest function `ACCRINTM`.
- Formula coverage: add periodic coupon accrued-interest calculation with `ACCRINT`.
- Formula coverage: add `MAKEARRAY` with row/column-indexed LAMBDA evaluation and 2D spill shape recovery.
- Formula coverage: add prorated straight-line depreciation with `AMORLINC`.
- Formula coverage: add prorated declining-balance depreciation with `AMORDEGRC`.
- Formula coverage: add the Classic math function `SQRTPI`.
- Formula coverage: add `BESSELJ`, `BESSELI`, `BESSELY`, and `BESSELK` for non-negative integer orders.
- Formula coverage: add `AVERAGEA`, `MINA`, `MAXA`, `ISEVEN`, and `ISODD`.
- Formula coverage: add the classic `ISPMT` finance function.
- Formula compatibility: add legacy aliases `MODE`, `GAMMADIST`, `GAMMAINV`, `CRITBINOM`, `CHIINV`, and `FINV`.
- Formula coverage: add the classic DBCS-aware text functions `FINDB`, `SEARCHB`, and `REPLACEB`.
- Formula coverage: add `VARA`, `VARPA`, `STDEVA`, and `STDEVPA` with logical/text coercion.
- Formula coverage: add the classic `FTEST` variance-equality test.
- Formula coverage: add the classic `TTEST` paired and two-sample t-test.
- Formula coverage: add the classic `CHITEST` chi-square test.
- Formula coverage: add headless-safe `HYPERLINK` display-text evaluation.
- Formula coverage: add the classic `VDB` variable declining-balance depreciation function.
- Formula compatibility: add legacy `TDIST` and `TINV` t-distribution functions.
- Formula compatibility: add the legacy `ECMA.CEILING` rounding alias.
- Formula coverage: add bounded reference-form `AREAS` evaluation.
- Formula coverage: add bounded, headless-safe `INFO` runtime metadata.
- Formula coverage: add odd-first-coupon bond `ODDFPRICE` and `ODDFYIELD`.
- Formula coverage: add odd-last-coupon bond `ODDLPRICE` and `ODDLYIELD`.
- Formula coverage: add dynamic-array `EXPAND` with rectangular padding.
- Formula coverage: add dynamic-array `TRIMRANGE` with configurable edge trimming.
- Formula coverage: add deterministic headless `PHONETIC` source-text fallback.
- Formula coverage: add side-effect-free UTF-8 `ENCODEURL` percent encoding.
- Formula compatibility: extend `AGGREGATE` across function numbers 7, 8, 10, 11, 13, and 17–21 and honor k arguments for LARGE/SMALL modes.
- Formula compatibility: extend `SUBTOTAL` to standard-deviation and variance modes 7, 8, 10, and 11.
- Formula coverage: extend `CONVERT` with force, frequency, information, and additional physical units.
- Formula coverage: add a side-effect-free bounded local XPath subset for `FILTERXML`.
- Formula coverage: add bounded one-column `GROUPBY` aggregation with filter and sort modes.
- Formula coverage: add bounded one-column `PIVOTBY` cross-tab aggregation.
- Formula coverage: add bounded regular-timeline `FORECAST.ETS` and seasonality detection.
- Formula coverage: add bounded `FORECAST.ETS.CONFINT` and `FORECAST.ETS.STAT` diagnostics.
- Formula coverage: add bounded `REGEXTEST`, `REGEXEXTRACT`, and `REGEXREPLACE` text functions.
- Formula coverage: add `ARRAYTOTEXT`, `PHI`, and `GAUSS` coverage.
- Formula coverage: add bounded `SINGLE` implicit-intersection behavior.
- Formula coverage: add bounded `ISFORMULA` cell and range inspection.
- Formula compatibility: extend `TEXTSPLIT` with row delimiters, case-insensitive matching, and padding.
- Formula coverage: add context-aware bounded `SHEET` and `SHEETS` functions.
- Formula coverage: add bounded `ISOMITTED` handling for explicit arguments.
- Formula parser: preserve empty argument slots and track missing higher-order LAMBDA bindings for `ISOMITTED`.
- Formula evaluation: support direct `LAMBDA(...)(...)` calls with omitted and explicit-empty argument distinction.
- Formula coverage: add `F.TEST`, `CHISQ.TEST`, and `DBCS` compatibility aliases.
- Formula coverage: add bounded `PERCENTOF` subset-to-total aggregation.
- Formula coverage: add the `T.TEST` compatibility alias.
- Formula coverage: add bounded fixed-rate `EUROCONVERT` with precision controls.
- Formula compatibility: make `MODE.MULT` return all tied modes as a sorted array while preserving scalar `MODE.SNGL`.
- Formula coverage: add complex arithmetic formulas `IMSUM`, `IMSUB`, `IMPRODUCT`, and `IMDIV`.
- Formula coverage: add complex conjugate, exponential, logarithm, square-root, and power formulas.
- Formula coverage: add complex trigonometric, hyperbolic, and reciprocal trigonometric formulas.
- Formula coverage: add complex inverse trigonometric formulas `IMASIN`, `IMACOS`, `IMATAN`, and `IMACOT`.
- Formula coverage: add complex inverse-hyperbolic and reciprocal-hyperbolic formulas.
- Formula coverage: add array-returning `TREND` and `GROWTH` regression predictions with constant/intercept and domain validation.
- Formula coverage: add single-variable `LINEST` coefficients and optional regression statistics.
- Formula coverage: add single-variable `LOGEST` exponential coefficients and optional regression statistics.
- Formula coverage: add bitwise, step/delta, and error-function engineering formulas.
- Formula coverage: add hyperbolic, reciprocal-trigonometric, and inverse-trigonometric formulas.
- Formula coverage: add combinatorics and pairwise sum-of-squares formulas.
- Formula coverage: add even/odd and precise/ISO ceiling-floor rounding formulas.
- Formula coverage: add decimal, binary, hexadecimal, and octal conversion formulas.
- Formula coverage: add Fisher transformation, standardization, z-test, and confidence interval formulas.
- Formula coverage: add cumulative loan payment, variable-rate future value, and fractional-dollar conversion formulas.
- Formula coverage: add gamma, chi-squared, F, Weibull, exponential, and lognormal distribution modes.
- Formula coverage: add unit conversion and Roman numeral conversion formulas.
- Formula coverage: add discounted-security and Treasury-bill financial formulas.
- Formula coverage: add binomial-range, negative-binomial, hypergeometric, and repeated-permutation formulas.
- Formula coverage: add common statistical functions `SUMSQ`, `GEOMEAN`, `HARMEAN`, `DEVSQ`, `AVEDEV`, exclusive percentile/rank, and inclusive/exclusive quartiles with argument-boundary regression tests.
- Formula coverage: add standard-normal, binomial, and Poisson distribution functions with PMF/CDF modes and boundary regression tests.
- Formula coverage: add gamma/log-gamma, beta distribution/inverse, chi-squared, and F-distribution functions with bounded numerical evaluation.
- Formula coverage: add two-tailed/right-tailed Student t distribution and inverse functions.
- Formula coverage: add `DAYS360` and `YEARFRAC` day-count conventions.
- Formula coverage: add depreciation, effective/nominal rate, and equivalent-growth financial functions.
- Formula coverage: add identity, multiplication, determinant, and inverse matrix functions.
- Formula coverage: add text cleanup/formatting and base conversion functions.
- Formula coverage: add linear-regression, forecast, and residual-error functions.

## [1.0.6] - 2026-09-10

- Extended G2d limited chart-series editing: smoothing, invert-if-negative and visibility (`delete`) of existing elements can be updated from the Rust/Python API and type stubs. Series, cache and Drawing relationships are preserved; chart creation, cache recalculation and Excel reopen are not done yet. Added load/save/ZIP-reread regressions using temporary copies of real Excel fixtures.

- Expanded the G4 independent formula oracle to 94 cases. All 85 cases comparable between LibreOffice and elixcee match (85/85); 9 cases this build cannot evaluate are stored as explicit skips. Array-argument flattening and the known shapes of `ROWS`/`COLUMNS` are also regression-tested. This is not an Excel oracle.
- G4 array-shape boundary: `ROWS`/`COLUMNS` now return the known shape of references, `SEQUENCE` and `TRANSPOSE`. A flat array of unknown shape is not guessed and stays 1×1; 126 Rust regressions pass.
- G2d chart-series editing: added a limited API to update a solid RGB line color. Theme, gradient and missing style chains are rejected rather than generated by guesswork; XML rewriter and Excel-fixture save regressions pass.
- G2d chart-series editing: added a limited API to update a solid RGB fill color. Theme, gradient and missing style chains are rejected rather than generated by guesswork; added XML rewriter regressions.
- G2d Drawing editing: added a limited API to update preset geometry. It validates against a bounded DrawingML vocabulary and rejects custom geometry and missing elements rather than generating them by guesswork.

- G5b pre-save relationship carry-over check: the existence check for retained parts now uses a HashSet lookup instead of a linear list scan. Output format and connection decisions are unchanged; types checked with `cargo check --lib --offline` (temporary target with debuginfo disabled). Speed/RSS impact not measured.

- G2d limited Drawing editing: `Vm.set_drawing_shape_line_dash` (including Python binding and type stub) updates an existing shape's `<a:prstDash>` with standard DrawingML values. Line creation, custom dashes and Excel reopen are not done yet.

- Automatic `Worksheet_Change` dispatch across multiple modules now resolves module names using the existing worksheet XML `sheetPr@codeName` in addition to the display name. codeName is limited to what is read from OOXML; full Excel event semantics of the VBA project and a real-Excel oracle are not done yet.

- G2d limited chart editing: `Vm.set_chart_legend_overlay` (including Python binding and type stub) adds or updates the legend's `c:overlay@val`. Other legend children, series, title and relationships are preserved; missing legends, chart creation and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_value` (including Python binding and type stub) adds or updates the first `c:dLbls@showVal` of an existing chart. Existing label children, series, axes and relationships are preserved; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_category` (including Python binding and type stub) adds or updates the first `c:dLbls@showCat` of an existing chart. Works together with showVal and preserves existing label children, series, axes and relationships; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_series_name` (including Python binding and type stub) adds or updates the first `c:dLbls@showSerName` of an existing chart. Works together with showVal/showCat and preserves existing label children, series, axes and relationships; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_percent` (including Python binding and type stub) adds or updates the first `c:dLbls@showPercent` of an existing chart. Existing data-label attributes, children, series, axes and relationships are preserved; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_leader_lines` (including Python binding and type stub) adds or updates the first `c:dLbls@showLeaderLines` of an existing chart. Existing data-label attributes, children, series, axes and relationships are preserved; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_bubble_size` (including Python binding and type stub) adds or updates the first `c:dLbls@showBubbleSize` of an existing chart. Existing data-label attributes, children, series, axes and relationships are preserved; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_show_legend_key` (including Python binding and type stub) adds or updates the first `c:dLbls@showLegendKey` of an existing chart. Existing data-label attributes, children, series, axes and relationships are preserved; creating new data-label elements and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_position` (including Python binding and type stub) adds or updates the first `c:dLbls/c:dLblPos@val` of an existing chart, limited to OOXML-defined values. Existing data-label attributes, children, series, axes and relationships are preserved; chart creation and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_number_format` (including Python binding and type stub) adds or updates, with validation, the first `c:dLbls/c:numFmt@formatCode` of an existing chart. `sourceLinked` and other data-label content are preserved; chart creation and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_data_labels_separator` (including Python binding and type stub) adds or updates, with validation, the first `c:dLbls/c:separator@val` of an existing chart. Existing data-label attributes, children, series, axes and relationships are preserved; chart creation and Excel reopen are not done yet.
- VBA `Cells(...).Value` writes now go through the unified write path, improving consistency with formula dirty invalidation, spill release and undo history.
- VBA `Range(...).Value` and qualified range writes also go through the shared path, treating a rectangular edit as one undo step while applying dependency invalidation and spill release.
- VBA `Range(...).Offset(...).Value` also goes through the shared write path and rejects wraparound outside 1-based coordinates.
- VBA `Range(...).Clear` now goes through the shared range path, applying formula dependency invalidation, spill release and per-rectangle undo.
- `.Clear` / `.ClearContents` on a Range object obtained with `Set` also go through the shared clear path (protection, undo, spill release, formula dirty invalidation). When the bound sheet differs from the active sheet, the bound sheet is updated.
- A Worksheet object's `.Range(...)` / `.Cells(row, col)` can now be obtained as Range objects, and later value writes and clears go to the bound sheet.
- During VBA execution with `run_sub_with_events`, `Worksheet_Change(Target As Range)` in the same Program can now be dispatched automatically after cell value writes. The existing EnableEvents, re-entrancy suppression and the no-events contract of plain `run_sub` are kept.
- Value writes and clears on a rectangular Range now notify once with the whole changed rectangle as `Target`, instead of firing per cell.
- Single-cell VBA formula writes also notify `Worksheet_Change`.
- Rectangular VBA formula writes also notify once after the write, with the whole rectangle as one `Target`.
- Multi-module execution with `run_sub_multi_with_events` can also notify a unique `Worksheet_Change` handler automatically after value/formula writes. Duplicate handlers are rejected.
- Further changes inside a `Worksheet_Change` handler are processed in order through a bounded queue; an endless event chain exceeding 64 cumulative events is an error.
- `Worksheet_Change(Target As Range)` can read `Target.Address`, `Target.Row` and `Target.Column`.
- `Worksheet_Change(Target As Range)` can read `Target.Cells.Count` for a single rectangle.
- `Worksheet_Change(Target As Range)` can read the bound worksheet name via `Target.Parent.Name`.
- G2d limited Drawing editing: `Vm.set_drawing_shape_rotation` (including Python binding and type stub) updates an existing shape's rotation in whole degrees. Shapes without an existing transform are rejected for safety.
- G2d limited Drawing editing: `Vm.set_drawing_shape_flip` (including Python binding and type stub) updates an existing shape's horizontal/vertical flip. Shapes without an existing transform are rejected for safety.
- G2d limited Drawing editing: `Vm.set_drawing_shape_fill` (including Python binding and type stub) updates an existing shape's solid fill color with RGB/ARGB hex. Theme and gradient fills are out of scope.
- G2d limited Drawing editing: `Vm.set_drawing_shape_line_color` (including Python binding and type stub) updates an existing shape's line color with RGB/ARGB hex. Shapes missing the line structure are rejected for safety.
- G2d limited Drawing editing: `Vm.set_drawing_shape_line_width` (including Python binding and type stub) updates an existing shape's line width in points.
- Multi-module VBA events: the `Worksheet_Change` module matching the active worksheet name is now selected deterministically; other ambiguous duplicate handlers are still rejected.
- Re-ran the self-contained local gate on macOS arm64 on 2026-09-10: 1,663 Rust tests across all targets, Clippy, Rustdoc, offline audit, 4 fuzz smokes, WASM, the npm tarball and a real Chrome smoke all passed. External Excel oracle, other OSes, external review and publishing are not done yet.
- `ClearContents` and `Clear` are now distinct: tracked cell number formats and comments are kept by the former and removed from the target cells by the latter.
- `Rows.Count` and `Columns.Count` can be evaluated for a single rectangle of a Range object.
- G2d limited chart editing: `Vm.set_chart_data_labels_number_format` (including Python binding and type stub) adds or updates, with validation, the first `c:dLbls/c:numFmt@formatCode` of an existing chart. `sourceLinked` and other data-label content are preserved; chart creation and Excel reopen are not done yet.
- Partial VBA events build: Python `Vm.set_cell(..., trigger_events=True)` can automatically dispatch the previously parsed VBA `Worksheet_Change(Target)` to the changed A1 cell. The default is still no events; EnableEvents, re-entrancy suppression and timeouts apply. Event chains, multi-handler ordering and an Excel oracle are not done yet.
- Strengthened consistency of VBA cell writes: Python `Vm.set_cell` now uses the VM's shared value-write path, applying 1-based coordinates, the variant budget, undo, spill release and formula AST/dirty dependency invalidation. An Excel oracle is not done yet.
- G2d limited chart editing: `Vm.set_chart_axis_title` (including Python binding and type stub) updates or adds an axis title by 0-based index in document order. Only the first title text run in the axis changes; series, chart title and relationships are preserved. Chart creation and Excel reopen are not done yet.
- G2d limited Drawing editing: `Vm.set_drawing_shape_hidden` (including Python binding and type stub) adds or updates `cNvPr@hidden` of an existing anchor. Geometry, shape content and relationships are preserved; Drawing creation and Excel reopen are not done yet.
- Partial G4/VBA compatibility build: connected `WorksheetFunction.TextJoin`, `WorksheetFunction.XLookup` and `WorksheetFunction.XMatch` to the VM. TEXTJOIN flattens ranges and can skip empty strings; XLOOKUP/XMATCH implement exact/wildcard match and search modes 1/-1/2/-2. Removed the old compat corpus's "not implemented" expectations. Full type coercion and Excel oracle comparison are not done yet.
- G2d limited chart editing: `Vm.set_chart_style` (including Python binding and type stub) updates an existing chart's `c:style@val` within 1..48 and adds it to the chart space when missing. Series, titles, legend and Drawing relationships are preserved; chart creation and Excel reopen are not done yet.
- Made event handlers more deterministic: duplicate `Workbook_Open`/`Worksheet_Change` in one Program are now rejected instead of picking the first.
- Partial `Worksheet_Change(Target As Range)` build: `run_worksheet_change` (Rust/Python) accepts an explicit A1 target. Target is bound as a temporary Range object; invalid ranges, type mismatches and re-entrancy are rejected or suppressed. Automatic firing from cell edits and event chains are not done yet.
- Added `Vm.run_sub_multi_with_events`, which can opt in to dispatching `Workbook_Open` first in multi-module runs too. Duplicate handlers across standard modules are rejected regardless of source traversal order.
- G2d limited chart editing: `Vm.set_chart_series_name_formula` (including Python binding) updates an existing series' name formula. Rejects a missing series index, `<c:tx>` or `<c:f>`, control characters and values over 16 KiB; other series, caches and Drawing relationships are preserved. Excel reopen is not done yet.
- G2d limited chart editing: `Vm.set_chart_title` (including Python binding) updates the first title text run of an existing chart, and adds a minimal rich-text title when none exists. Validates XML escaping, missing text in an existing title, control characters and a 16 KiB limit; surrounding chart XML and Drawing relationships are preserved. Chart creation, full multi-run editing and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_legend_position` (including Python binding) updates an existing chart's legend position within `b`/`tr`/`r`/`l`/`t`, and adds a minimal legend when missing. Chart XML outside the legend and the Drawing/relationship chain are preserved; chart creation and Excel reopen are not done yet.
- G2d limited Drawing editing: `Vm.set_drawing_anchor` (including Python binding) updates the from/to cells of an existing two-cell anchor in 1-based coordinates. Shape content, offsets and relationships are preserved; one-cell anchors and invalid coordinates are rejected. Drawing creation, general shape editing and Excel reopen are not done yet.
- G2d limited chart editing: `Vm.set_chart_series_cache` (including Python binding) updates an existing series' category/value cache. Only the point count and values of the existing `strCache`/`numCache` are replaced; formula, formatCode, cache type and surrounding XML are preserved. Cache creation/recalculation, chart creation and Excel reopen are not done yet.
- When a chart series has no cache, `strCache`/`numCache` is now created without changing the existing `strRef`/`numRef`, and the point count and values are then saved.
- G2d limited Drawing editing: `Vm.set_drawing_shape_name` (including Python binding) updates `cNvPr name` inside an existing drawing anchor. Supports two-cell, one-cell and absolute anchors and preserves geometry, shape content and relationships. Drawing creation, general shape-attribute editing and Excel reopen are not done yet.
- G2d limited Drawing editing: `Vm.set_drawing_shape_description` (including Python binding) adds or updates the optional `cNvPr descr` inside an existing drawing anchor, with XML escaping and the existing shape structure preserved. Drawing creation, general shape-attribute editing and Excel reopen are not done yet.
- G2d limited Drawing editing: `Vm.set_drawing_shape_title` (including Python binding) adds or updates the optional `cNvPr title` inside an existing drawing anchor. Geometry, shape content and relationships are preserved; Drawing creation, general shape-attribute editing and Excel reopen are not done yet.
- When several modules define a UDT with the same name, bare type names are now resolved using the module that owns the running Sub/Function/Property as the scope, while qualified `Module.Type` references and module-local resolution of nested UDTs are kept. Duplicate Types within one module and flat-namespace collisions of Subs/Functions are still rejected.
- G2d limited Pivot editing: `Vm.set_pivot_cache_refresh_on_load` (including Python binding) adds or updates `refreshOnLoad` of an existing cache definition. It does no external fetch, cache-record change or pivot re-aggregation; refresh and reopen on the Excel side are unverified.
- G2d limited Pivot editing: `Vm.set_pivot_cache_field_caption` (including Python binding) updates the `name` of an existing cache field. sharedItems, cache records and the PivotTable layout are preserved; changing cache values, re-aggregation and Excel reopen are not done yet.
- Extended event handling: `run_with_events` (Rust/Python) can explicitly dispatch `Workbook_Open` first. Plain `run`/`run_sub` still never run events automatically, and the main macro does not run if the open handler fails.
- Partial VBA events build: explicitly named zero-argument `Workbook_Open`/`Workbook_BeforeClose`/`Worksheet_Change`/`Worksheet_Calculate`/`Worksheet_SelectionChange` handlers can be run from `Vm.run_event` (including Python binding). Disabling via `Application.EnableEvents`, re-entrancy suppression and the existing execution budget apply. Automatic firing, `Worksheet_Change(Target)` binding, multi-handler ordering and event chains are not done yet.
- Strengthened the VBA safety boundary: in default headless execution, `ThisWorkbook.Save`/`ThisWorkbook.Close` are no longer treated as implicit successes and are rejected as external effects. Verified with the structured runtime-failure category `E1011` and regression tests. Actual saving, post-Close state, event integration and an Excel oracle are not done yet.
- G2d local implementation: `Vm.set_chart_series_formulas` updates the category/value formulas of each series in an existing chart. 0-based series selection, rejection of missing charts/series/references and preservation of the Drawing/relationship chain are verified on real fixtures. Chart creation, cache recalculation, general Drawing shape editing and Excel reopen are not done yet.
- G2d local implementation: `Vm.set_pivot_worksheet_source` makes limited updates to `worksheetSource` of an existing worksheet-backed Pivot cache. The sheet or A1 `ref` can change, but cache records, PivotTable layout and aggregation are not changed. Preservation of the Chart/Pivot reference chain and regressions are verified on synthetic fixtures; table sources and Excel reopen are not done yet.
- Recorded the reproduction steps and results for G2d limited Chart/Pivot editing in `docs/measurements/g2d-object-editing-2026-09-09.md`, separating local BUILD evidence from the unverified boundaries (Excel reopen, re-aggregation, other OSes, external comparison).
- Partial VBA runtime-error diagnostics build: the VM keeps the failure category during execution in a structured side channel, and CLI JSON uses it first. Blocked external effects get `E1011`, and the existing `E1006` (duplicate module name) is kept. Pre-run/compile errors and full migration of every error site are not done yet.
- Moved runtime-failure classification to where failures happen: the VM records blocked external effects and MsgBox rejection by `error_on_msgbox` directly as `RuntimeFailureKind`. String errors for existing users are kept, and only unmigrated paths use fallback classification. Typed migration of every error site and an Excel oracle are not done yet.
- Same-name UDTs in one or several modules are detected case-insensitively and explicitly rejected as `E1012` both before execution and in `check --json`. This prevents duplicate declarations and last-wins type overrides; module-qualified UDT resolution and diagnostic locations are not done yet.
- The parser now keeps module-qualified UDT type names (e.g. `Types.Point`) and resolves them to the type definition in that module. Same-name UDTs mixed across modules are still rejected as ambiguous.
- Set the next speed target: 1.1× the current speed (90.9% of the time or less) for 17 cells, 1,000×10 and 10,000×10 under the same conditions. Quoted ratios against openpyxl are a provisional baseline until reproduced, and the target is judged after re-measurement that includes durability and output checks.
- Measured a Deflate level 1 writer candidate under the same conditions: 1,000×10 and 10,000×10 reached 1.1× the current speed, but 17 cells only 1.02×, so the all-case target including fixed sync cost is not met. Output size also grew, so this stays an evaluation item before adoption.
- Added a writer optimization that copies unchanged passthrough entries and styles.xml still compressed. Large cases showed about 1.30× in same-run before/after comparisons, but 17 cells did not reach the target. Raw copy of workbook.xml/rels was not adopted because of relationship-ID mismatches.
- Source ZIP parsing and raw copy now reuse the same validated archive. Further same-condition measurements: 1,000×10 at 1.28× and 10,000×10 at 1.27×. 17 cells is at 1.02×, so the target including fixed sync cost is still open.
- Withdrew the raw-copy candidate for `[Content_Types].xml` and the root `_rels/.rels`, because source-specific Defaults and relationship-ID order do not match the paired ZIP-part contract. Writer generation is kept; only the safe raw copies of sharedStrings/styles and general passthrough remain.
- A stable 120-sample measurement still put 17 cells at only 1.06×; excluding single-run noise, it is judged not met. Large cases stay at 1.26–1.37×.
- Added a candidate that raw-copies an unchanged `sharedStrings.xml` with matching order from the validated source ZIP. A 40-sample same-condition measurement gave 1.03× for 17 cells, 1.30× for 1,000×10 and 1.35× for 10,000×10. When the string table changes it is generated as before; round-trip, sync and atomic rename are verified in all cases. The 1.1× target including 17 cells is not met yet.
- The `sharedStrings.xml` match check now compares directly against indexes and no longer builds a temporary string table for the check. Order, count and content mismatches are covered by regression tests.
- Re-ran the self-contained local gate: 1,583 Rust tests, strict clippy/Rustdoc/offline audit, 4 fuzz smokes, JS typecheck, a real tarball consumer, WASM and a real Chrome browser smoke all passed. This is local macOS evidence; Linux/Windows, Excel oracle, external review and publishing are not treated as done.
- Added a large 20-pair measurement: p50 1.289× / 1.252× for 100k / 400k cells and 1.196× for 1m cells across 4 sheets. ZIP member comparison and independent full-cell openpyxl checks passed in every case; 1m is recorded as below the 1.2× target.
- Added a dependency classification of remaining work to the ROADMAP, separating local implementation, local measurement, Excel/other-OS environments and external services/future publishing. States the policy of not substituting local evidence for external results that have not been done.
- To fix source drift of workspace-dependency crates found during crates.io publish verification, the published patch version of `elixcee-types` is now explicitly pinned before the root crate is verified.

## [1.0.5] - 2026-09-09

- G3: the raw `sheetId` of loaded XLSX/XLSM is now separate from the lowercase lookup key and tab position, so Python `Vm.sheet_id()`/`Vm.sheet_name_for_id()` still resolve after rename/reorder. Assigning guessed IDs to new/ODS sheets, history after deletion, and using raw IDs as formula node keys are not done yet.
- L5 declarative plugin schema is now an allowlist: undefined executable fields such as `module`/`code` are also rejected at registration.
- L5 (vs LogiSheets): added a declarative plugin registry to the private JavaScript runtime. Plugins are limited to immutable, data-only operation plans; registered callbacks/modules, arbitrary code and external I/O are rejected. Per-plugin capability grants, maxPlugins/operation/JSON budgets, dry-run by default and atomic apply to the Workbook/WASM editor are regression-tested.
- Added the G6 migration and boundary guide: a short summary of when to use native Python, the CLI or private JavaScript, the external-link policy, known OOXML/VBA/constant-memory boundaries, and the separation between local verification and Excel/other-OS/competitor-comparison evidence.
- L5 safety boundary (vs LogiSheets): added a data-only operation-plan API to the private runtime. Cell writes of finite numbers, strings and booleans are validated against the matching capability, count and JSON byte budget; dry-run is the default and changes apply only with an explicit `apply: true`. Arbitrary code execution, external I/O and typed table/validation projections are not done yet.
- Added `setString`/`setBoolean` to the L4 shared-runtime WASM `WorkbookEditor`, and brought coordinate-boundary and finite-number validation of typed cell writes (including `setNumber`) to the Node/browser distribution artifacts.
- The WASM build now passes `wasm-opt -Oz` explicitly, keeping the payload after the typed-editor additions at 961,710 bytes (+9.72% over baseline) so the existing 10% growth gate passes without changing the baseline.
- Added the existing Python `tables()`/`data_validations()` metadata APIs to `elixcee.pyi` as TypedDicts, exposing the table/validation structure projection to static type users. No formula evaluation or cell-value validation is done.
- G2d: for simple sheet renames only, `<c:f>` references in chart XML are rewritten (validated with the existing formula parser) and saved with the Drawing owner/relationships preserved, verified on real fixtures. Chart creation, general Chart/Drawing editing, Pivot updates and Excel reopen checks are not done yet.
- G2d: for simple sheet renames only, `worksheetSource@sheet` of the Pivot cache definition is updated. The cache body, cacheId, table sources and pivot aggregation are unchanged; general Pivot source/cache editing and Excel reopen checks are not done yet.
- Added the G2 External Links safety policy. The default `preserve` never fetches or runs external URLs, `reject` refuses before loading, and `drop` removes the owners/relationships/parts on save. Excel oracle calibration of external-reference formulas is not done yet.
- Added a G4 dispatcher contract audit: argument forms, supported/unsupported modes, regression-test references and Excel-oracle-unverified status of mode-rich functions are declared in `compat/formula-contracts.json` and checked by the local gate. This does not indicate an Excel match rate.
- G2c safety build: sheet renames and row/column structure changes on workbooks with Chart/Drawing or Pivot are now explicitly rejected before saving when the references cannot be updated, so stale chart anchors or pivot sources are never saved as success. The actual reference-update API is not done yet.
- Added the G0 OOXML compatibility matrix, which records and checks read, preserve, edit, recalculate and Excel reopen as independent states for Charts, Pivot, Drawings and External Links. Fixes the boundary so `preserved` and `unverified` are never confused with compatibility success.
- Unified the product description in the README, v1 support contract, docs index and internal policy: elixcee is a headless Excel workbook automation runtime that handles workbook editing, recalculation of supported formulas and running/diagnosing data-processing VBA in one model, not a VBA-only tool. The supported scope and the boundary of not being fully Excel-compatible are unchanged.
- Completed G4 2D `SORT` argument boundaries: non-integer `sort_index` and `sort_order` other than `1/-1` are rejected with `#VALUE!`. `by_col` follows the existing truthy conversion, preventing misbehavior from implicit integer rounding or Boolean-only handling. Excel oracle comparison is not done yet.
- G4 2D `SORTBY` also limits each sort order to `1/-1`, and invalid order arguments in the middle of several keys are explicitly rejected with `#VALUE!`. Excel oracle comparison is not done yet.
- G4 `TAKE`/`DROP` now return explicit errors for non-integer, non-finite and zero row/column counts instead of handling them silently. Existing behavior for positive/negative direction and counts beyond the available range is kept. Excel oracle comparison is not done yet.
- G4 `CHOOSECOLS`/`CHOOSEROWS` reject non-integer and non-finite row/column indexes with `#VALUE!`, preventing implicit truncation of floats. Excel oracle comparison is not done yet.
- G4 2D `FILTER` evaluates comparison conditions on generated arrays such as `SEQUENCE` element by element and propagates the compared matrix shape to include. Both row and column conditions are connected to the default spill path. Compound includes and Excel oracle comparison are not done yet.
- G4 `FILTER` can combine `(cond1)*(cond2)` as AND and `(cond1)+(cond2)` as OR element by element. Added regression tests including broadcasting of condition lengths and rejection of mismatches. Excel oracle comparison is not done yet.
- G4 `SEQUENCE`/`RANDARRAY` validate row/column sizes as positive integers, preventing implicit float truncation and overflow in size calculations. Excel oracle comparison is not done yet.
- G4 1D `SORT`/`SORTBY` also limit sort order to `1/-1`, removing implicit rounding that differed from the 2D path. Excel oracle comparison is not done yet.
- G4 `INDEX` rejects non-integer and non-finite row/column numbers with `#VALUE!`, unifying the boundary with array-form zero and out-of-range errors. Excel oracle comparison is not done yet.
- G4 `MATCH` limits `match_type` to the integers `-1/0/1` and rejects implicit truncation such as `0.5` with `#VALUE!`. Excel oracle comparison is not done yet.
- G4 `VLOOKUP`/`HLOOKUP` reject non-integer and negative return column/row numbers with `#VALUE!`, keeping `#REF!` for out-of-range as before. Excel oracle comparison is not done yet.
- G4 dynamic-array foundation: added `ArrayShape` and `Variant::array_shape()` without changing the existing flat `Variant::Array`. A non-empty array is treated as one row and an empty array as occupying no area. 2D shape generation, spill placement on worksheets and collision handling are not implemented yet.
- G4 spill preparation: added `SpillRect` in 1-based worksheet coordinates. Coordinate bounds, cell positions, empty arrays and rectangle collisions can be checked in one place, but actual worksheet writes and `#SPILL!` generation are not implemented yet.
- G4 spill planning API: the VM's `plan_spill_for_value()` checks in advance the area an array result occupies and collisions with existing non-Empty cells. Actual spill placement on worksheets and dependency updates are not implemented yet.
- G4 spill apply API: added `apply_spill_for_value()`, which writes the anchor and spill cells in one go after the collision check, keeping the anchor's formula. Connection to automatic recalculation and tracking of old spill areas are not implemented yet.
- G4 spill ownership: the rectangle of each anchor is now tracked in the VM and edit history. Re-applying the same anchor releases old spill cells outside the new range, and undo/redo restores ownership too. Automatic recalculation and multi-row shapes are not implemented yet.
- G4 stale-spill handling: a manual edit of an old spill cell or replacing the anchor formula releases that anchor's old spill ownership and derived cells.
- G4 spill dependency order: formulas that reference spill cells are added to the topological sort as dependencies on the anchor formula. Automatic spill recalculation and cross-sheet dependencies are not implemented yet.
- G4 spill recalculation API: extended `recalculate_all_with_spills()`. It processes array anchors on every sheet, restores the caller's active sheet and then recalculates dependent formulas. The default behavior of the existing `recalculate_all()` is unchanged.
- G4 2D spill preparation: added `apply_spill_matrix()`, which validates the row widths of a rectangular matrix and applies it keeping `ArrayShape(rows, cols)` and the anchor formula.
- G4 2D spill wiring: the formula shapes of `SEQUENCE` / `RANDARRAY` / `TRANSPOSE` / `WRAPCOLS` / `WRAPROWS` are restored by the default `recalculate_all_with_spills()` and connected to 2D rectangular spills and dependency recalculation. Shape propagation for all array functions and Excel oracle comparison are not done yet.
- Extended G4 shape propagation: 2D results of `VSTACK` / `HSTACK` are placed in the correct rectangle by the default spill recalculation. Inputs of different widths/heights pad the missing area with `#N/A`. Excel oracle comparison is not done yet.
- Extended G4 shape propagation: `FILTER` on a 2D range keeps its output width and is connected to the default spill recalculation. All combinations of include shapes, inputs of different widths and Excel oracle comparison are not done yet.
- Extended G4 shape propagation: row- and column-wise `TAKE` / `DROP` based on the source array shape, and the optional column-count argument, are connected to the default spill recalculation. Invalid arguments and Excel oracle comparison are not done yet.
- Extended G4 shape propagation: the output axis of `UNIQUE` / `SORT` on a single-column source and of `TOCOL` / `TOROW` is connected to the default spill recalculation. Full semantics for 2D sources and Excel oracle comparison are not done yet.
- Extended G4 shape propagation: the full range, row array and column array of `INDEX(range,0,0)` are connected to the default spill recalculation with the source range's shape. General 2D slicing and Excel oracle comparison are not done yet.
- Extended G4 2D array support: `CHOOSECOLS` / `CHOOSEROWS` select by row/column and connect the resulting shape to the default spill recalculation. Invalid arguments and Excel oracle comparison are not done yet.
- G5a internal path: reading and reporting defined names now fetches only `xl/workbook.xml` with validation, without rereading or keeping sibling payloads such as worksheets and tables. This does not mean all parts are lazy on save or that constant memory is achieved.
- G5a internal path: unedited table XML is no longer kept in the raw map for saving; only edited tables are refetched from the source ZIP and patched. This does not mean all passthrough is lazy or that constant memory is achieved.
- G5b internal path: merged the parsing indexes for worksheet relationship XML, removing duplicate parsing copies of the same `.rels` payload. This does not mean passthrough bytes are lazy or that constant memory is achieved.
- G5b internal path: raw relationship XML bytes are no longer kept in the save map and are copied lazily from the source ZIP. Only the worksheet `.rels` of new tables is patched and written. This does not mean all payloads are lazy or that constant memory is achieved.
- G5b internal path: after relationship connection/pruning analysis, the `.rels` bytes in `raw_entries` are released, keeping only the parsing index and entry names. This does not mean all payloads are lazy or that constant memory is achieved.
- Updated the G5 measurement record: re-measured appending 100,000/250,000 rows with the current 1.0.4 release wheel in separate processes. Long-running normal-VM cases are explicitly marked as not measured.
- Changed the G5 normal-VM measurement harness to `set_range` batches of 4,096 rows and recorded normal-fresh save and RSS results for 100,000/250,000 rows. RSS at 250,000 rows varied widely between two runs, so it is not used as evidence for constant memory or 3-OS support.
- Large range edits no longer add a full VM undo snapshot for each operation inside a transaction; on commit the whole transaction is recorded as one undo step. The normal-VM measurement harness also uses this atomic bulk-edit path.
- Under the same conditions, normal-fresh re-measurement cut RSS p95 from 623.22 MiB to 118.30 MiB at 100,000 rows and from 1,920.73 MiB to 203.61 MiB at 250,000 rows. This is the effect of trimming undo history, not evidence of constant memory.
- Measured the transaction path up to 1,000,000 rows: append at RSS p95 19.44 MiB and normal-fresh at 753.20 MiB. ZIP, worksheet shape, last row and output checks passed, but this does not show constant memory on Linux/Windows or for the normal VM.
- Documented the transaction and undo/redo APIs, and that a whole transaction is one undo step, in the Python type stubs and README.
- Starting a transaction no longer copies the existing redo history; added a regression that abort keeps the existing redo history.
- Updated the append-cache Criterion baseline for the current 1.0.4: reference 106.88 ms and cached 94.98 ms at 5,000 rows. This is a local microbenchmark observation, not a 1.2× or end-to-end speed claim.
- Re-measured the controlled matrix for formula dirty propagation: single-input chain 1.2825 ms, warm noop 1.2363 ms, structure rebuild 1.3090 ms and 1,000 independent inputs 1.1570 ms. No general speed advantage of the dirty path is claimed; treated as a negative result.
- Added a local optimization where the dirty-closure queue carries formula plan indexes directly; single-input chain measured 1.2538 ms (about 2.2% faster than before). Rebuild is unchanged at 1.3223 ms, so no general speed advantage is claimed.
- After the queue-index change, re-measured warm noop at 1.2012 ms and 1,000 independent inputs at 1.1502 ms; neither is a significant difference. The effect is treated as limited to the single-input chain.
- Ran the full workspace regression for the current 1.0.4 candidate: 1,549 Rust unit tests, blackbox, CLI, property, 52 XLSX round-trip tests, bench smoke and the WASM crate all passed. This is local regression evidence, not evidence for 3 OSes or an Excel oracle.
- Ran workspace-wide strict clippy (`-D warnings`) on all targets for the current 1.0.4 candidate; it passed with no warnings. This is static-check evidence, not evidence for 3 OSes or an Excel oracle.
- Checked the CI, publish, release and crates-publish workflows with `actionlint`: no errors. Kept separate from GitHub Actions run results and completion of 3-OS measurements.
- Ran the measurement-boundary check and the reader/stream-writer measurement validator self-tests; all passed. This is a local gate that keeps unverified measurements out of published artifacts, not evidence of 3-OS measurements or an Excel oracle.
- With a tracked formula plan, the full formula consistency scan is skipped on every run and used as a fallback only when tracking is invalidated (e.g. by `cells_mut()`). Related regressions for dirty formulas, cycles and manual→automatic pass.
- Re-measured under the same Criterion conditions: single-input chain 1.0217 ms, warm noop 0.96091 ms and 1,000 independent inputs 0.89674 ms. The improvement is limited to the tracked-edit fast path, and the increase of structure rebuild to 1.3737 ms is recorded too.
- G4 formula compatibility: added `IFNA`. Lazy evaluation that falls back only on `#N/A` and propagates other errors such as `#DIV/0!` is fixed by regression tests. Excel oracle comparison and an inventory of unsupported modes across all functions are not done yet.
- G4 lookup compatibility: added wildcard `match_mode=2` to `XLOOKUP` and binary `search_mode=2/-2` for sorted numeric ranges. Combining wildcard with binary and unknown modes are explicit errors; Excel oracle comparison and exhaustive calibration of binary modes are not done yet.
- G4 lookup consistency: `XMATCH` also gets wildcard `match_mode=2` and binary `search_mode=2/-2` for sorted numeric ranges. Unknown modes are explicit errors instead of falling back to a normal search. Excel oracle comparison is not done yet.
- Completed G4 lookup boundaries: `HLOOKUP` returns `#VALUE!` for row number 0 and `#REF!` for out-of-range, the same explicit boundary as `VLOOKUP`, fixed by regression tests.
- Completed G4 lookup boundaries: `INDEX` returns `#VALUE!` for row/column number 0 and `#REF!` for out-of-range, preventing wrong cell references from integer underflow.
- G4 `MATCH` exact search now handles string wildcards `*` / `?` case-insensitively and returns `#VALUE!` for undefined match types.
- `MATCH` wildcard search now treats the Excel escapes `~*`, `~?` and `~~` as literals; patterns with escapes are also evaluated with a bounded DP.
- G4 dispatcher inventory foundation: added `check-formula-dispatch.py`, which extracts canonical names, aliases and duplicates from the actual formula dispatch table. It is a local gate against unmeasured inflation of the function count; the Excel oracle match rate is not measured.
- Added `--check-docs` to the dispatcher inventory, which checks the worksheet function table in `FUNCTIONS.md` against the 218 names actually dispatched (207 canonical / 11 aliases). Argument forms, unsupported modes and the Excel oracle match rate are not measured.
- `XLOOKUP` / `XMATCH` match/search modes now return `#VALUE!` for non-integer, non-finite and out-of-range values instead of truncating them.
- Added the array form of `INDEX` with row number 0 or column number 0, returning a column, row or the whole range as a `Variant::Array`. Spill placement on worksheets is not implemented yet.

## [1.0.4] - 2026-09-07

- Reworded the product description in the README and v1 support contract: a headless workbook automation runtime covering formula calculation, workbook editing, saving and VBA execution, not only VBA execution.
- First step of G3: added an API to register sheet-local named ranges to the Rust VM and Python, and formula evaluation now prefers the host sheet's local name over a global name. On load, simple A1/range definedNames are imported with their scope, and simple qualified targets are evaluated too. Dynamic/structured names are not supported yet.
- References of loaded simple definedNames now follow row/column inserts and deletes and sheet renames. Full updating of localSheetId on sheet moves/additions is not supported yet.
- Dynamic definedNames expressible with `OFFSET` are expanded into the formula AST and can be evaluated as aggregate inputs such as `SUM(DynamicRange)`. Structured/external references are not supported yet.
- A simple `TableName[ColumnName]` is normalized to the table's data-row range at evaluation, so `SUM(TableName[ColumnName])` can be evaluated in the workbook dependency graph. Complex specifiers are not supported yet.
- Static specifiers `[#Headers]`, `[#Data]`, `[#Totals]`, `[#All]` and column specifiers can be normalized to table ranges. Host-row-dependent specifiers such as `[@Column]` are not supported yet.
- In data rows of the same table, `Table[@Column]` and `Table[[#This Row],[Column]]` are normalized to cell references in the host row. Implicit row context outside the table or on another sheet is not supported yet.
- `Table[[Column1]:[Column2]]` and contiguous multi-column forms of each static specifier can be normalized to table ranges.
- Internal normalized identifiers no longer collide with cell references when table or column names contain digits, and structured formulas following column deletion are fixed by regression tests.
- Structured-reference normalization now skips string literals and parts of longer identifiers, and a cyclic formula dependency graph is reported via `hasFormulaCycle` in WASM diagnostics. Recalculation of cyclic formulas is still best-effort using cached values.
- When the condition of `IF` returns an Excel error value, the error is now propagated instead of being treated as false. As before, only the needed true/false branch is evaluated lazily.
- When the argument of `NOT` is an Excel error value, the error is now propagated instead of being treated as false.
- `AND`/`OR` now evaluate all arguments and propagate Excel error values to the result even when the outcome could be decided early from booleans. Recovery with `IFERROR` is fixed by regression tests too.
- `XOR` also evaluates all arguments and propagates Excel error values among them to the result.
- Ready nodes and the remaining cycle of the workbook formula dependency graph are now stably sorted, making recalculation and diagnostic order deterministic for the same input.
- Added a regression that cycle diagnostics treat qualified cross-sheet cell references as dependency edges too.

- Added re-emission of the Pivot cache owner and a save-time check that internal relationships reach the cache definition/records. Pivot re-aggregation and editing are not supported yet.
- Added a safety boundary: after a sheet rename, row/column structure edit or sheet move/delete, Drawing/Pivot owners whose references cannot be updated yet are not restored on save. They are kept as before for value-cell edits.

- Added the LogiSheets competitive track, breaking workbook formula dependencies, a shared Rust/WASM runtime, undo/redo and a safe plugin/AI boundary into L0–L6.
- Added workbook-wide dependency-ordered recalculation for formulas with sheet-qualified references. WASM/Node/browser APIs, an incremental dependency graph and undo/redo are still not done.
- Added an interval-style path that builds dependency edges between formula nodes without expanding every cell of large ranges, and formula expansion of simple runtime named ranges.
- Added workbook dirty tracking: a value-cell change recalculates only its dependents through direct references, range references and formula chains. A full interval tree, dynamic/structured named ranges and WASM/Node/browser parity are not done yet.
- Added full-workbook calculation of the shared Rust formula runtime as WASM `calculateWorkbook(bytes)` and updated the bundled Node/browser bridge. A JS-side incremental API, diagnostics and worker/async loading are not done yet.
- Added `diagnoseWorkbook(bytes)` to WASM, returning sheet count, formula count, qualified formula count and parse error count as structured JSON.
- Added undo/redo of up to 128 operations for cell/range values and cell formulas to the Rust VM and Python API. Sheet operations and a JS/WASM history API are not done yet.
- Added edit transaction begin/commit/abort to the Rust VM and Python API; abort restores the edits and the prior undo/redo history. Nested transactions are rejected.
- Added a stateful `WorkbookEditor` to WASM, so `setNumber`, `recalculate`, `undo`/`redo` and transactions are available from the shared Rust runtime in Node/browser. OOXML writing stays on the JavaScript side as before.
- `WorkbookEditor`, `calculateWorkbook` and `diagnoseWorkbook` are available from the `@elixcee/xlsx/runtime` subpath without changing the compatible root export.
- Added Node/browser condition checks for the runtime subpath and a 10% size-growth gate against a deliberately updated payload baseline to the WASM smoke. The current baseline is the measured value after adding WorkbookEditor.
- The externalReferences owner is now restored in the regenerated workbook and rewritten to new relationship IDs matching the source Type/Target. Unresolved external references are omitted instead of emitting a dangling owner. Pivot caches and external fetching are not supported.
- For worksheet drawing/legacyDrawing owners, the chain from r:id to rels, relative target and output part is checked on save; dangling owners are not restored when it is missing or duplicated. Transitive checks of charts/images are not done yet.
- `.rels` attached to internal parts such as Drawings are also checked transitively, detecting missing chart/image targets. Pivot cache connection checks are not done yet.

## [1.0.3] - 2026-09-06

- Implemented G5 save-memory reductions in stages: large passthrough payloads such as images and VBA, unedited tables, conditional worksheet rels and unedited styles are copied lazily from the source ZIP, and worksheet/workbook XML and passthrough XML are released per output unit. Edited parts are kept and patched as before.
- Implemented per-row, total-work and column-count limits in the Python append writer, and unified temp cleanup on abort, close-before-rename and the sync path. Added `create_stream_bounded`, RSS/temp-disk measurement, XML escape/huge-string calibration, a manual 3-OS CI matrix and a measurement JSON validator.
- Local verification for G5: 1,709 Rust tests across the whole workspace and all targets, 52 XLSX round-trip tests, strict clippy, rustfmt and actionlint. Linux/Windows measurements, Excel reopen, a constant-memory guarantee and full laziness of workbook rels etc. are not done yet.

## [1.0.2] - 2026-09-06

Performance figures are as recorded at measurement time in each linked document (a development tree labeled 1.0.1). Do not confuse them with comparisons against the published 1.0.1 or with re-measurements of the 1.0.2 tag itself.

- Fixed JS `sheet_to_html` to escape and show `cell.h` by default instead of dropping it. Raw HTML output still requires an explicit `rawHtml: true`. The JS package stays private.
- Reorganized the CLI contract, roadmap, per-language READMEs and the compatibility/resource/distribution boundary documents, and moved the 0.x change history to a separate document. Past measurement conditions and unmet results are kept.
- Also excluded the formula calibration binary from the Cargo package, and unified the publish workflow so that a normal v tag builds the CLI distributions.
- Supported the measurement helper tools on Linux and warning checks on WASM. Atomic output still closes the file before renaming.
- For large XLSX files, the per-row tree/array on save was replaced by a single coordinate sort, and cell addresses are generated on the stack. The reader reuses attribute arrays and cell-type work areas and reduces the cost of checking tag boundaries, duplicate attributes and forbidden declarations. In 20 alternating pairs against the previous implementation, overall medians for 100k/400k/1M cells (250k × 4 sheets) were 1.180×/1.318×/1.196×; the strict 1.2× target is met only at 400k cells. Byte equality of every extracted ZIP part, all-target tests and all-feature clippy pass, and save durability, input limits and version are unchanged. See `docs/benchmarks/workbook-large-speedup-2026-09-06.md` for raw data and small/mixed-string regression measurements.
- Opaque XML element search now checks for absent element names first and replaces temporary `String` allocation of tag names with borrows. Shared-string collection sorts only string cells by coordinate, removing needless sort/lookup of numeric cells. In 40 alternating pairs against the previous implementation, 10k/100k numeric cells and 10k mixed cells became about 2× faster, with byte equality of every extracted ZIP part. Small cases are about 1.09×, below the 1.2× target. Save durability and version are unchanged; details are in `docs/benchmarks/workbook-speedup120-2026-09-06.md`.
- Added a comparison worker pinned to ClosedXML 0.105.1 / .NET SDK 10.0.400. On macOS with the same input, edits, `F_FULLFSYNC`, atomic rename and reread conditions, elixcee, ClosedXML and openpyxl were measured on 3 cases × 30 iterations × 2 runs. In every case of both runs the elixcee median was below ClosedXML, but given large p95 swings under heavy load and per-round reversals, the results are recorded as provisional in `docs/benchmarks/workbook-closedxml-2026-09-06.md`. No C# dependency was added to the product.
- Fixed: when formula text is changed through the public low-level cell map, the warm dependency plan is now invalidated and re-evaluated.
- Worksheet XML is now streamed directly to the destination `ZipWriter` through a sink instead of being built into a large temporary `String`. Reducing the full retention of passthrough entries is still not done.
- Passthrough entries are now moved by ownership after metadata parsing, removing a needless double clone of the save payload. Lazy extraction of the whole raw ZIP is still not done.
- The normal writer no longer keeps shared-string text twice (index plus a separate `Vec<String>`) and writes directly from the owning index. Lazy extraction of styles, all auxiliary indexes and the whole raw ZIP is still not done.
- Non-XML passthrough payloads such as images and VBA no longer stay resident in the raw map on save; each is reread from the source ZIP and transferred one at a time. Lazy extraction of XML/rels and overall constant memory are still not done.
- Lazy passthrough parts are copied directly from the source ZIP entry to the output ZIP without a temporary `Vec<u8>`. Needed XML/rels and the VM's full cell storage still stay in memory.
- Writer-owned styles/workbook/[Content_Types] parts are moved out of the raw map on save, cutting needless clones with the parsed values. The effective map for cell/row/column style edits clones an overlay only for the target sheet.
- Worksheet source XML is also moved by ownership after the delete check, cutting a duplicate clone with the raw map.
- Style edits that don't change font/fill/border now rebuild only cellXfs without expanding the large shared style table.
- Before a direct copy of lazy passthrough, the source ZIP is revalidated and the actual copied size of the entry is checked against the expected size.
- Added a local calibration binary for formula dirty propagation that prints p50/p95 while checking that dirty and full-rescan representative values match.
- Extended formula dirty propagation calibration to a controlled matrix of 100/1,000 formulas, recording p50/p95 and full-rescan agreement for each case.
- Added Unix peak RSS and user/system CPU counters to the formula dirty propagation measurement binary.
- Added p50/p95 calibration for the manual→automatic transition and circular references, extending the dirty propagation measurement matrix.
- Saved release-profile 10-iteration dirty/full matrix and resource counter results to the measurement artifacts.
- After the writer worksheet sink / passthrough clone reductions, ran a release save soak of representative XLSX files 3 times and saved the round-trip and allocator results.
- Extended the formula dirty propagation release matrix to 30 iterations and saved p95 reproducibility to the measurement artifacts.
- Added a first XLSX speed comparison of elixcee, openpyxl and LibreOffice, plus publishable benchmark artifacts that include non-comparable conditions.
- Recorded an initial 5 iterations of the openpyxl comparison with an fsync after saving. Because this did not match Rust `sync_all` (`F_FULLFSYNC`) on macOS, the claim that this initial measurement was a fair comparison was withdrawn.
- Added an explicit `save_workbook_fast` API that skips the final fsync without changing the standard durability guarantee. The fast path is less crash-safe, so its use is limited.
- The XLSX writer now uses 64 KiB buffers before and after compression and seek-free ZIP output, cutting small writes while keeping the standard `sync_all`/atomic rename. Median save time for 10k/100k numeric cells dropped by about 49%/55%.
- Measured a comparison with openpyxl 3.1.2 matched down to macOS `F_FULLFSYNC`: 3 cases, 30 iterations plus an independent 40 iterations. Load/edit/save/reload medians of the unreleased Rust API were 1.90–2.98× faster on re-measurement. See `docs/benchmarks/workbook-equal-durable-2026-09-06.md` for conditions, p95 and all raw data.
- Added a pure in-VM `Scripting.Dictionary` adapter supporting `New`, adding/looking up/removing keys, `CompareMode` and key enumeration in insertion order; `CreateObject` stays blocked as an external effect.
- Added the VBA built-in `Collection`: `New Collection`, 1-based indexes, case-insensitive keys, `Add`/`Remove`/`Item`/`Count`, value/object `For Each`, `Set` retrieval of object-valued items, `With`, reference aliases, reachability collection and an element budget.
- Added `Call c.Add(...)`/`Call c.Remove(...)` syntax for Collection and basic object integration for exported class modules (creation, instance fields, initialization, Sub/Function, Collection/`For Each`/`With`).
- Added non-indexed Property Get/Let/Set in class modules, object-valued fields/arguments, `Class_Terminate`, `Implements` signature checks, the Private/Friend boundary and class object arrays.
- Added indexed `Property Get/Let/Set`, object-returning class `Function`s that take typed arguments, and strict Sub/Function/Property dispatch that keeps the declared interface type (including `With`).
- Added relative `.Cells`/`.Range` on Range objects, 1-based default `Item`/`Value`, and relative references inside `With`.
- Added Worksheet `Name`/`Index`/`Visible`/`UsedRange`/`Activate`/`Select` and Workbook `Name`/`ActiveSheet`/`Worksheets.Count`/`Sheets.Count` for direct and object references. Held Worksheet/Range references keep pointing at the same sheet after a sheet rename.
- Extended `Range.SpecialCells(Type[, Value])` to all `XlCellType` constants, supporting constant/formula type masks, blanks, the last cell, data validation, conditional formatting, legacy comments, error 1004 when nothing matches, and a scan budget.
- Split the remaining work on Range, Collection, events and external objects by safety boundary and added it to the roadmap.
- Fixed a race so a pre-created CLI cancel file is always honored even when a small input finishes before the watcher thread's first poll.

## [1.0.1] - 2026-09-04

- Passed the reader's total work budget, deadline and cooperative cancellation through Rust/Python/CLI; the CLI can stop safely on SIGINT and a cancel file.
- Cancellation is checked at ZIP/XML chunk boundaries, and cancellation, large inputs, repeated resource reclamation and the read/mutate/write paths were calibrated with local fixtures.
- XML events now use borrows/`Cow`, and worksheet syntax, resource and shared-string checks are merged with cell construction into a single pass.
- Conversion from `WorkbookSheet` to the VM now moves ownership, removing needless clones of cell values, formulas and sheet metadata.
- With a macOS arm64 release build, 400,000 dense cells and 3 local comparisons, the median reader→VM load time dropped from about 1,386.5 ms to 650.5 ms (about 2.13×; see `docs/measurements/reader-optimization-2026-09-04.md` for conditions and limits).
- Added the reader measurement-artifact semantic validator, rejection self-tests and a Cargo package boundary check to CI.

## [1.0.0] - 2026-09-01

- Fixed the documented data-processing subset and safe failure behavior as the v1 support contract.
- Published the `supported`, `preserved`, `warned`, `rejected` and `unverified` boundaries without claiming full Excel/VBA compatibility.
- Updated the release notation in the README and security model to 1.0.0.

## Older releases

Moved to the [0.x change history](docs/history/CHANGELOG-0.x.md). Past records are kept there.
- Extended G4 2D array support: added row/column-wise de-duplication to `UNIQUE` and row/column sorting to `SORT`, connecting the result shape to the default spill recalculation. exactly_once, type coercion and Excel oracle comparison are not done yet.
- Extended G4 2D array support: `SORTBY` sorts 2D data by rows according to several single-column sort-by arrays and their ascending/descending orders, connecting the result shape to the default spill recalculation. Type coercion and Excel oracle comparison are not done yet.
- Extended G4 2D array support: added row/column include for `FILTER` on generated 2D arrays and connected the result shape. Includes other than row/column vectors are explicit errors, and the existing Range path is kept. Compound includes and Excel oracle comparison are not done yet.
- G4 2D `UNIQUE` now follows the existing truthy conversion for `exactly_once`/`by_col`, so numeric flags other than Booleans work too. Full type semantics and Excel oracle comparison are not done yet.
- G4 `MATCH` approximate search (`match_type=1/-1`) now checks that the input range is ascending/descending, returning `#N/A` early for unsorted ranges and `#VALUE!` for non-comparable mixed types. Full Excel type coercion and oracle calibration are not done yet.
- G4 `LOOKUP` now checks that the approximate-search vector is ascending, returning `#N/A` early for unsorted ranges and `#VALUE!` for non-comparable values. Full Excel type coercion and oracle calibration are not done yet.
- G4 `VLOOKUP`/`HLOOKUP` approximate mode now checks that the key column/row is ascending, returning `#N/A` for unsorted ranges and `#VALUE!` for non-comparable values before the binary search. Full Excel type coercion and oracle calibration are not done yet.
- G4 `XLOOKUP`/`XMATCH` binary search modes (`2/-2`) now check that the lookup array is ascending/descending; added regressions returning `#N/A` for unsorted ranges and `#VALUE!` for non-comparable values. Full Excel type coercion and oracle calibration are not done yet.
- G4 `LOOKUP`/`XLOOKUP` now check that the lookup array and result/return array have the same number of elements; added argument-form regressions rejecting mismatches with `#VALUE!`.
- The vector form of `LOOKUP` rejects lookup arrays that are not a single row/column, and checks that the result vector has the same row/column orientation as the lookup vector.
- `MATCH`/`XMATCH` also limit the lookup array to a single row/column; added regressions rejecting flattened search over a 2D rectangle with `#VALUE!`.
- Expanded dynamic-array logical evaluation: `AND` and `OR` now aggregate array elements, while `NOT` broadcasts elementwise and preserves element errors for `IFERROR`.
- Extended `XOR` to aggregate bounded dynamic-array elements with the same deterministic error propagation.
- Extended `SWITCH` to broadcast bounded array expressions through first-match and default branches.
- Corrected `SUM` and `AVERAGE` to propagate worksheet and array errors instead of silently dropping them.
- Applied the same worksheet and array error propagation to `MIN`, `MAX`, `PRODUCT`, and `MEDIAN`.
- Corrected `COUNT` and `COUNTA` to count bounded dynamic-array elements with Excel-compatible Date, Error, Empty, and empty-string boundaries.
- Corrected conditional aggregators to propagate errors from selected `SUMIF(S)`, `AVERAGEIF(S)`, `MAXIFS`, and `MINIFS` result cells.
- Added bounded dynamic-array flattening for the conditional aggregation family, including `COUNTIF(S)` and result-range alignment.
- Unified A-statistics coercion and error handling for `AVERAGEA`, `MINA`, `MAXA`, `VARA`, and `VARPA`, including bounded dynamic arrays.
- Extended classic standard-deviation and variance functions to consume bounded dynamic-array elements.
- Extended paired statistics to consume equal-length bounded dynamic arrays through the shared collector.
- `INDIRECT` range references and absolute R1C1 form, and `OFFSET` source-range dimensions and height/width, are evaluated as bounded arrays and connected to `SUM` and dynamic-array use. Relative R1C1, external references and Excel oracle calibration are not done yet.
