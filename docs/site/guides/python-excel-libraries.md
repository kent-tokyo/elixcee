---
title: Python libraries for Excel files - openpyxl, pandas, xlwings, elixcee
description: Which Python library to use for reading, writing, recalculating or automating Excel files, and when Excel itself is required.
lang: en
---
# Which Python library should I use for Excel files?

It depends on whether you need formulas calculated or macros run.

| You need | Consider |
|---|---|
| Read and write cells and styles, broad file-feature support | openpyxl |
| Load tables into data frames | pandas (with openpyxl or another engine) |
| Write new, richly formatted files | XlsxWriter |
| Control a running Excel, with every Excel feature | xlwings (needs Excel on Windows or macOS) |
| Calculate formulas or run VBA without Excel | elixcee, or LibreOffice in headless mode |

## Where elixcee fits

- Recalculates supported formulas after you edit a file.
- Runs data-processing VBA headlessly and reports what it skipped.
- Reads `.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`, CSV and more.
- Offers an [openpyxl-style API](../openpyxl-migration.md) and
  [pandas helpers](../pandas.md).
- Has a pure Rust engine: no C or C++ libraries are built or bundled.
- Ships as a Python package, Rust crate, CLI and [MCP server](excel-mcp-server.md).

## Where it does not

elixcee covers a documented subset of Excel. For charts, Pivot tables and other
rich features, openpyxl, XlsxWriter or Excel itself may be the better choice.
`elixcee report book.xlsm` tells you what would not work for a given file.
Measured timings, with versions and dates, are in the
[benchmarks](https://github.com/kent-tokyo/elixcee/blob/main/docs/benchmarks/README.md).
