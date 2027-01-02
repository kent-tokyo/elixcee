# elixcee

[![CI](https://github.com/kent-tokyo/elixcee/actions/workflows/ci.yml/badge.svg)](https://github.com/kent-tokyo/elixcee/actions/workflows/ci.yml)
[![Docs](https://docs.rs/elixcee/badge.svg)](https://docs.rs/elixcee/1.11.0/elixcee/)
[![Version](https://img.shields.io/badge/version-1.11.0-blue.svg)](https://github.com/kent-tokyo/elixcee/releases/tag/v1.11.0)
[![codecov](https://codecov.io/gh/kent-tokyo/elixcee/graph/badge.svg)](https://codecov.io/gh/kent-tokyo/elixcee)
[![Ask DeepWiki](https://img.shields.io/badge/Ask-DeepWiki-blue)](https://deepwiki.com/kent-tokyo/elixcee)
[![Pure Rust](https://img.shields.io/badge/pure-Rust-orange?logo=rust)](docs/xlsx-architecture.md#pure-rust)

Headless Excel workbook automation in Rust and Python. Edit `.xlsx`/`.xlsm`
files, recalculate supported formulas, and run or diagnose data-processing VBA
without Microsoft Excel. A CLI, reusable Rust/WASM runtime crates, and an
experimental JavaScript/WASM package are also included.

**Pure Rust engine.** The Rust crates, CLI, MCP server, Python extension and
WASM module build and bundle no C or C++ libraries, and CI rejects dependencies
that do. The npm package reads, writes and formats numbers in the same Rust code.
The Python and JavaScript API layers are written in their own languages:
[details and exceptions](docs/xlsx-architecture.md#pure-rust).

The current release is `1.11.0`. The browser playground demonstrates range
selection, cell editing, formatting, filters, tables, chart previews,
worksheet-backed Pivot summaries, sheet operations, formula recalculation, and
bounded VBA execution.

[English](README.md) | [日本語](README_ja.md) | [中文](README_zh.md)

## Start here

Documentation site: <https://kent-tokyo.github.io/elixcee/>. Common questions:
[run VBA without Excel](docs/site/guides/run-vba-without-excel.md),
[recalculate formulas in Python](docs/site/guides/recalculate-excel-formulas-python.md),
[choose a Python Excel library](docs/site/guides/python-excel-libraries.md),
[use Excel files from AI agents](docs/site/guides/excel-mcp-server.md),
[test VBA in CI](docs/site/guides/test-vba-in-ci.md).

1. [Quick start](docs/quickstart.md) — install and run the first operation.
2. [Beginner tutorial](docs/tutorial-beginners.md) — edit cells, calculate formulas, and run VBA.
3. [Browser playground](https://kent-tokyo.github.io/elixcee/playground/) — try it without installing anything.

The playground switches between English, Japanese, and Simplified Chinese.
For local playground work, see [playground/README.md](playground/README.md).

## Install

```bash
pip install elixcee
```

CLI binaries are available from [GitHub Releases](https://github.com/kent-tokyo/elixcee/releases).

The reusable Rust crates are `elixcee` (native/Python runtime) and
`elixcee-wasm` (browser/Node bridge). They provide headless reading, supported
formula calculation, diagnostics, and bounded workbook editing. The
[elixcee-wasm API docs](https://docs.rs/elixcee-wasm) are available separately.
Browser and Node.js applications can install the independently versioned
JavaScript package with `npm install @elixcee/xlsx`.
[Playground](https://kent-tokyo.github.io/elixcee/playground/) is a separate
static web app: it combines the WASM runtime with an Excel-like UI. See the [crate/API boundary](docs/crate-api-boundary.md)
for the exact contract.

## Python

```python
import elixcee

vm = elixcee.load_workbook("input.xlsx")
vm.set_cell(1, 1, 10)                 # Excel-style 1-based coordinates
vm.set_cell_formula(1, 2, "=A1*2")
vm.recalculate()
vm.run("""Sub Macro()
    Cells(1, 3).Value = Cells(1, 2).Value + 1
End Sub""", "Macro")
vm.save_workbook("output.xlsx")
```

For Japanese Excel results from `TEXT` and `DOLLAR`, call
`vm.set_formula_locale("ja-JP")` before `vm.recalculate()`. The setting
applies to that VM and is not saved in the file. Choose it when loading with
`elixcee.load_workbook("input.xlsx", formula_locale="ja-JP")` (or
`elixcee.Vm(formula_locale="ja-JP")`), read it back with `vm.formula_locale`,
and pass `--formula-locale ja-JP` to the CLI. The default is `en-US`.

Where VBA defaults differ from Excel, `vm.set_excel_compat(True)` (CLI:
`--excel-compat`) follows Excel: a cell reads assigned text as typed input
(`"10"` becomes a number), string comparison is Binary, `TypeName(1)` is
`Integer`, and writing to a missing sheet is error 9. It is off by default in
1.x and planned as the default in 2.0
([guide](docs/excel-compat.md)).

Coming from openpyxl? `import elixcee.openpyxl as openpyxl` gives the familiar
`wb["Sheet"]["A1"].value` object API on top of the same engine; see the
[migration guide](docs/openpyxl-migration.md). For pandas,
`elixcee.pandas.read_excel`/`to_excel` replace `pd.read_excel`/`df.to_excel`
without openpyxl ([guide](docs/pandas.md)).

The Python API also provides ranges, sorting, merges, styles, tables,
validation, hidden rows/columns, undo/redo, events, streaming row I/O, and
bounded reader/execution controls. See [elixcee.pyi](elixcee.pyi) for the API.

## Benchmarks

On an Apple M4, ElixCee 1.11.0 measured the following median times for a single
XLSX worksheet with 100,000 data rows and 10 columns of numbers and short text.

| API | Read values | Stream writes |
|---|---:|---:|
| Rust | 0.025 s | 0.044 s |
| Python | 0.042 s | 0.182 s |

For the same file, calamine read in 0.166 s and rust_xlsxwriter wrote in 0.357 s in
Rust; python-calamine read in 0.376 s and XlsxWriter wrote in 2.119 s in Python.
Recalculating 44,000 formulas takes 29 ms, against 573 ms in 1.10.0.

The [1.11.0 report](docs/benchmarks/release-1.11.0-2027-01-02.md) covers Python, Rust,
.NET, JavaScript and Java libraries, LibreOffice, VBA operations and memory use, and
says where elixcee is not ahead, such as output file size.
[Benchmark index](docs/benchmarks/README.md)

## CLI

```text
elixcee <file.bas>... <MacroName> --file input.xlsx --output result.xlsx
elixcee check <file.bas>... [--entry MacroName] [--json]
elixcee snapshot <workbook.xlsx|ods> [--json]
elixcee validate <workbook.xlsx> [--json]
elixcee repair <workbook.xlsx> [-o fixed.xlsx] [--json]
elixcee audit <workbook.xlsx> [--json]
elixcee diff <before.xlsx> <after.xlsx> [--json]
elixcee report <workbook.xlsm> [--verify] [--macro Name]... [--sequence] [--expect after.xlsm]
               [--excel-compat] [--html out.html] [--json]
elixcee report --directory <folder> [--verify] [--html out.html] [--json]
elixcee convert <input> <output>
elixcee diagnose <file.bas>... <MacroName> --file input.xlsx [--json]
elixcee test-workbook fixture.toml [--json]
```

`report` says whether a workbook can run without Excel and lists what stands
in the way: macros it cannot parse or call, dialogs, UserForms, other
applications' objects, unknown worksheet functions, and parts only Excel acts
on. By default it only reads the file.

`--verify` also recalculates every formula and compares it with the value Excel
saved in the file, and `--macro Name` runs that macro in memory, with no file
access. Nothing is written back. Formulas that follow `NOW`, `TODAY` or `RAND`
are not compared, and each differing cell is labelled `propagated`, `external`,
`unsupported`, `rounding`, `stale` (a bare reference to a constant whose saved
value disagrees, so the file was not recalculated) or `unexplained`. A file saved by another library may
hold placeholder values, which then show as differences.

The verdict is `verified` only when nothing was found and every formula matched.
A workbook with macros also needs `--expect after.xlsm`, a copy saved by Excel
after it ran the same macros, to end with the same cells: that a macro ran does
not show that its results are right. `--sequence` runs several `--macro`s one
after another on one copy, and `--excel-compat` follows Excel where the VBA
defaults differ. The JSON lists under `unchecked` what was not looked at.

`--directory` reports on
a whole folder, and `--html` writes a page for people who do not use a terminal.

`validate` finds the structural problems that make Excel offer to repair a
file, whichever library wrote it ([docs](docs/validate.md)). `repair` fixes
them, and recovers files that do not open at all (a truncated download, a
broken ZIP, malformed XML), into a new file with a list of every change
([docs](docs/repair.md)). Use `--json` for automation. The stable output contract is documented in
[docs/agent-contract.md](docs/agent-contract.md).

`audit` reports formulas that look wrong next to their neighbours, and
`Vm.analyze_structural_edit()` shows what a row or column change would break
before you make it ([docs](docs/audit.md)).

## MCP server

`elixcee-mcp` lets AI assistants such as Claude open workbooks, read and write
cells and formulas, recalculate, run or check VBA, and save — over the
[Model Context Protocol](https://modelcontextprotocol.io). Files stay inside
the folders you allow, and VBA runs in elixcee's sandboxed VM.

```bash
claude mcp add elixcee -- uvx elixcee-mcp --root ~/Documents/Spreadsheets
```

`uvx` comes with [uv](https://docs.astral.sh/uv/). In Claude Desktop, open
`elixcee-mcp.mcpb` from the newest
[`mcp-v…` release](https://github.com/kent-tokyo/elixcee/releases?q=mcp-v)
instead; with Rust, run `cargo install elixcee-mcp`.

It can also undo its edits, show what changed, and find likely formula
mistakes. See [crates/elixcee-mcp](crates/elixcee-mcp/README.md) for the tools
and other clients, and the
[comparison with excel-mcp-server](docs/mcp-comparison.md).

## Supported scope

The runtime covers common data-processing VBA (`If`, `For`, `Do`, `Select Case`,
`With`, arrays, multiple sheets, `Range`/`Cells`, and selected collections),
including everyday idioms such as `Range("A" & n)`,
`Cells(Rows.Count, "A").End(xlUp).Row`, `Offset`/`Resize`, `Range.Find`,
`WorksheetFunction.VLookup`, sheet code names, `Font`/`Interior` formatting
and `Selection`/`ActiveCell`,
plus arithmetic, lookup, text, logical, date/time, statistical, financial,
reference, and dynamic-array formulas.

It is not a full Excel desktop replacement. UI operations are modeled or
skipped, and every skipped statement is reported with the run's result
(`--fail-on-unsupported` makes it an error instead). Chart/Drawing/Pivot editing and formula compatibility
remain bounded features; unsupported OOXML parts may be preserved, lost, or
rejected depending on the operation. The browser playground rejects external
links, PivotTables/PivotCaches, embedded media, threaded comments, slicers,
and custom XML when lossless preservation is not available.

**Password-protected workbooks**: with a release CLI binary (or a build with the
`decrypt` feature),
`ELIXCEE_PASSWORD=... elixcee decrypt locked.xlsx plain.xlsx` (or give the
password on stdin). From Python, `elixcee.decrypt_workbook(data, password)`
returns the plain file's bytes; from Rust, enable `decrypt` and call
`elixcee::reader::decrypt_workbook`. AES-encrypted
`.xlsx`/`.xlsm` only; the integrity checksum is not verified.

**Input formats**: `.xlsx`/`.xlsm`/`.xltx`/`.xltm`/`.xlam`, `.xls`/`.xlt`/`.xla`,
`.xlsb`, `.ods`/`.ots`/`.fods`, `.csv`/`.tsv`/`.tab`/`.txt`, `.html`/`.htm` and
SpreadsheetML 2003 `.xml`, dBASE `.dbf`, SYLK `.slk`, `.dif`, Apple Numbers
`.numbers`, web archives `.mht`/`.mhtml`, WPS Office `.et`/`.ett`, Gnumeric
`.gnumeric`, `.json`, JSON Lines `.jsonl`/`.ndjson` and Markdown tables `.md`.
Output is `.xlsx`/`.xlsm`/`.xltx`/`.xltm`/`.xlsb`/`.xls`/`.ods`/`.ots`/`.fods`,
`.csv`/`.tsv`/`.tab`/`.txt`, `.html`/`.htm`, SpreadsheetML `.xml`,
`.json`, `.jsonl`/`.ndjson`, `.md`, dBASE `.dbf`, SYLK `.slk` and `.dif`,
plus `.xlt` templates;
CSV, TSV, HTML, SpreadsheetML, JSON and Markdown output hold cached values only
(CSV, TSV, HTML and JSON Lines the active sheet), and `elixcee convert` converts between any of these
formats. The `.dbf`, `.slk` and `.dif` outputs hold the active sheet's values: `.dbf`
takes field names from the first row and uses Windows-1252 or Shift_JIS with the
`legacy-formats` feature, and SYLK, DIF and other `.dbf` text is UTF-8, which
some applications only read when told the encoding. JSON is one object with an array of rows per sheet; JSON Lines is one object per
row, keyed by the first row. OpenDocument output keeps values, formulas, merged ranges and number, date
and time formats.
`.xlsb`, `.xls` and `.xlt` output keeps values, formulas, fonts, solid fills,
borders, alignment, number formats, column widths, row heights, hidden rows and
columns, merged ranges, defined names and sheet visibility, and nothing else (no
other fills, conditional formats, charts, print settings or VBA project). A formula that uses a defined name, a table or external
reference, an array constant or a function newer than Excel 2007 is saved as its
cached value. `.xls` sheets end at row 65,536 and column IV (saving more is an
error), and functions added since Excel 2003 (`IFERROR`, `SUMIFS`, `EDATE`, ...)
are saved there as cached values.
CSV values are typed as `elixcee convert` types them.
`.numbers` input gives cell values (a formula's last result), dates, durations
and merged ranges; a sheet with several tables becomes one worksheet per table
(`Sheet - Table`), and other styles, charts and images are not read.
Gnumeric files keep no formula results: loading a workbook and `elixcee
convert` calculate them, while the lighter readers (`read_values`, the CSV
helpers) leave formula cells blank.

Binary `.xlsb` and legacy `.xls` files can be read (values, formulas, number
formats, merges, sheet visibility) and saved as `.xlsx`, in every build. From
Rust, `reader::WorkbookReader` reads any of these from memory or a path of any
name, and `reader::rows::RowReader` streams `.xlsx` and `.xlsb` rows. Rust
users reading Shift_JIS/GBK/Big5/EUC-KR text files or Excel 5.0/95 workbooks in
those code pages enable the `legacy-formats` feature (the Python wheel and the
CLI include it). CSV and TSV import and export is in
`elixcee.csv` (`read_csv`, `write_csv`, `csv_to_xlsx`, `xlsx_to_csv`, and the
tab-separated `read_tsv`, `write_tsv`, `tsv_to_xlsx`, `xlsx_to_tsv`; a `.tsv`
path is tab-separated in the CSV functions too). From the command line,
`elixcee convert in.tsv out.xlsx` and `elixcee convert book.xlsx out.csv
[--sheet Data]` do the same conversions.

Parquet and JSON Lines table conversion APIs are described in
[tabular interchange](docs/tabular-interchange.md).

Before porting a macro, read [VBA at a glance](FUNCTIONS.md#vba-at-a-glance):
which common idioms run today, which don't yet and what to write instead, and
what is blocked on purpose (files, `Shell`, `CreateObject`, `Workbooks.Open` of
files the host did not pass in with `--workbook`).
`elixcee check Module1.bas` reports unsupported code before running it.

See the [v1 support contract](docs/v1-support-contract.md),
[formula list](FUNCTIONS.md), [limits](docs/limits.md),
[Rust API compatibility](docs/rust-api.md), and the measured
[compatibility metrics](docs/compat-metrics.md) (parse, run, same result as
Excel, Excel reopen) before adoption.

## Japanese, Chinese and Korean

Workbooks in Japanese, Chinese and Korean work end to end:

- Furigana stays out of cell values on read and survives a save.
- Names in any script: `=SUM(金額)`, `=売上!A1`, `=LET(税率,0.1,A1*税率)`.
- `ASC`/`JIS` with voiced and small kana, `LENB` byte widths, full-width
  digits in `VALUE` and arithmetic.
- `TEXT` and VBA `Format` with Japanese eras (令和元年), `aaa`/`aaaa`
  weekdays (水曜日), `[DBNum1-3]` kanji numerals (千二百三十四), and
  `[$-411]`/`[$-804]`/`[$-412]` month and weekday names (星期三, 수요일).
- VBA `StrConv` with `vbWide`/`vbNarrow`/`vbKatakana`/`vbHiragana`.
- CSV/TSV in Shift_JIS, GBK, Big5 or EUC-KR, read and written by
  `elixcee convert --encoding` and `elixcee.csv`.

Details and known gaps: [docs/cjk.md](docs/cjk.md).

## European languages

- `[$-40E]`/`[$-hu-HU]`, `[$-407]`, `[$-40C]` and 20 more European locale
  tags give Excel's month, weekday and AM/PM names (március, Mittwoch, du.),
  checked against Excel for every name.
- CSV/TSV with `;`, a decimal comma and Windows code pages:
  `elixcee convert in.csv out.xlsx --encoding windows-1250 --decimal , --thousands space`,
  or `read_csv(..., encoding="cp1250", decimal=",")` in Python.

Details and known gaps: [docs/european.md](docs/european.md).

## Development

See the [roadmap](ROADMAP.md) for current priorities and release gates.
Unreleased changes are listed in [CHANGELOG.md](CHANGELOG.md).

License: [MIT](docs/licensing.md). See [third-party notices](THIRD_PARTY_NOTICES.md).
