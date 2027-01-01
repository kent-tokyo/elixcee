# ElixCee 1.11.0 benchmarks

Measured on 2027-01-02 (JST) with `v1.11.0`
(`2f4f4951ad592ad284902aacb4fe38b7aa0e6afa`) on an Apple M4 with 10 CPU cores and
16 GiB of memory, running macOS 27.2.1 (26B131), Rust 1.100.0, Python 3.13.6,
.NET 10.0.11 and Node.js 24.5.0, on AC power. The suites ran one after another,
each starting with a 1-minute load average below 3. Java libraries were measured
on [a Linux machine](#java-and-javascript-on-linux). The workloads use synthetic
fixtures, and the timings describe these hosts and the listed APIs and settings.

Compare elixcee versions with the tables that measure them in
[one run](#file-operations-by-version), not with the
[1.3.2 report](release-1.3.2-2026-12-26.md): most of the other libraries are newer
here.

[Versions, hashes, build commands and run log](raw-1.11.0/env-1.11.0.txt) ·
[All raw samples](raw-1.11.0/)

## Summary

- **VBA and formulas are where 1.11.0 is faster.** Recalculating 44,000 formulas
  takes 29 ms instead of 573 ms in 1.10.0, and row insert and delete loops take
  about a quarter of the time.
- **Reading, writing and editing files is unchanged** since 1.3.2, within about 2%.
- At 1,000,010 cells, ElixCee read values 6.8× as fast as calamine and 6.0× as
  fast as Sylvan.Data.Excel, the fastest .NET reader measured, and streamed
  writes 7.0× as fast as SpreadCheetah and 8.2× as fast as rust_xlsxwriter.
- **Not better:** ElixCee's files are 14–17% larger than rust_xlsxwriter's;
  writing through `Vm` uses more memory than rust_xlsxwriter's default mode and
  far more than its streaming modes; the Parquet batch path saves memory, not
  time; and writing 5,000 formulas one by one was slower than in 1.10.0.

## Native XLSX: Rust, .NET and JavaScript

One sheet with 100,000 data rows, 10 columns, and a header (1,000,010 cells):
integers, floats, and repeated short strings. Three rounds of three timed calls
per library, each library in its own process per round. The Rust worker used
Cargo's default `release` profile. Memory is not listed for .NET and Node.js,
whose heap sizing makes it incomparable.

| Operation | Library or API | Median (s) | Sample range (s) | Peak RSS (MiB) | Output (MB) |
|---|---|---:|---:|---:|---:|
| Read | ElixCee `read_values` | 0.025 | 0.024–0.027 | 73 | — |
| Read | ElixCee `Vm::load_workbook_file` + `read_rect` | 0.052 | 0.050–0.055 | 181 | — |
| Read | ElixCee `read_workbook` | 0.055 | 0.054–0.060 | 138 | — |
| Read | Sylvan.Data.Excel (.NET) | 0.146 | 0.145–0.302 | — | — |
| Read | calamine | 0.166 | 0.164–0.172 | 158 | — |
| Read | MiniExcel (.NET) | 0.345 | 0.342–0.356 | — | — |
| Read | EPPlus (.NET) | 0.676 | 0.628–0.805 | — | — |
| Read | ExcelJS streaming (Node.js) | 0.710 | 0.683–0.878 | — | — |
| Read | SheetJS (Node.js) | 1.009 | 1.001–1.030 | — | — |
| Read | ClosedXML (.NET) | 1.144 | 1.108–1.237 | — | — |
| Read | umya-spreadsheet | 1.340 | 1.322–1.355 | 343 | — |
| Write | ElixCee `XlsxStreamWriter` | 0.044 | 0.042–0.045 | 10 | 4.98 |
| Write | ElixCee `Vm` | 0.095 | 0.092–0.100 | 149 | 5.10 |
| Write | SpreadCheetah (.NET) | 0.307 | 0.251–0.337 | — | 4.19 |
| Write | MiniExcel (.NET) | 0.325 | 0.236–0.685 | — | 8.51 |
| Write | rust_xlsxwriter | 0.357 | 0.350–0.360 | 135 | 4.38 |
| Write | rust_xlsxwriter `low_memory` | 0.366 | 0.362–0.381 | 8 | 4.30 |
| Write | rust_xlsxwriter `constant_memory` | 0.374 | 0.370–0.388 | 8 | 4.26 |
| Write | ExcelJS streaming (Node.js) | 0.532 | 0.527–0.551 | — | 5.88 |
| Write | ClosedXML (.NET) | 0.956 | 0.943–0.964 | — | 4.52 |
| Write | umya-spreadsheet | 1.203 | 1.190–1.248 | 342 | 4.43 |
| Write | EPPlus (.NET) | 1.234 | 1.191–1.244 | — | 4.21 |
| Write | SheetJS (Node.js) | 1.373 | 1.359–1.588 | — | 11.81 |
| Edit | ElixCee `Vm` | 0.078 | 0.074–0.082 | 155 | 5.11 |
| Edit | umya-spreadsheet | 1.864 | 1.845–1.947 | 378 | 4.43 |

SpreadCheetah and MiniExcel writes vary widely between samples, so small gaps
between them mean nothing.

### 4 million cells

The same sheet with 400,000 data rows (4,000,010 cells), one round of three calls.

| Operation | Library or API | Median (s) | Sample range (s) | Peak RSS (MiB) | Output (MB) |
|---|---|---:|---:|---:|---:|
| Read | ElixCee `read_values` | 0.090 | 0.089–0.097 | 251 | — |
| Read | ElixCee `Vm::load_workbook_file` + `read_rect` | 0.200 | 0.194–0.213 | 682 | — |
| Read | ElixCee `read_workbook` | 0.224 | 0.221–0.243 | 516 | — |
| Read | calamine | 0.662 | 0.656–0.675 | 454 | — |
| Write | ElixCee `XlsxStreamWriter` | 0.170 | 0.170–0.182 | 11 | 20.34 |
| Write | ElixCee `Vm` | 0.382 | 0.380–0.411 | 551 | 20.52 |
| Write | rust_xlsxwriter | 1.460 | 1.454–1.493 | 515 | 17.74 |
| Write | rust_xlsxwriter `low_memory` | 1.478 | 1.474–1.485 | 8 | 17.44 |
| Write | rust_xlsxwriter `constant_memory` | 1.569 | 1.527–1.595 | 8 | 17.08 |
| Edit | ElixCee `Vm` | 0.305 | 0.301–0.319 | 528 | 20.52 |

Streaming writes stay at 11 MiB. Times grow about in step with the data.

## Python XLSX

Five runs per case; medians. ElixCee's Python save and stream close include file
synchronization. Versions: openpyxl 3.1.5, XlsxWriter 3.3.8, python-calamine
0.12.0, rustpy-xlsxwriter 0.11.0, PyExcelerate 0.13.0, fastexcel 0.22.0, polars
2.2.0, pandas 3.1.2. python-calamine 0.12 also reads merged cells by default; that
setting was left on.

| Operation | Library or API | 10,000 rows (s) | 100,000 rows (s) |
|---|---|---:|---:|
| Write | ElixCee (create_stream) | 0.022 | 0.182 |
| Write | ElixCee (Vm.set_range) | 0.028 | 0.214 |
| Write | rustpy-xlsxwriter (records) | 0.056 | 0.375 |
| Write | PyExcelerate | 0.200 | 2.052 |
| Write | XlsxWriter (constant_memory) | 0.206 | 2.084 |
| Write | XlsxWriter | 0.189 | 2.119 |
| Write | openpyxl (write_only) | 0.254 | 2.539 |
| Write | openpyxl | 0.274 | 3.184 |
| Read to rows | ElixCee (read_values) | 0.006 | 0.042 |
| Read to rows | ElixCee (load_workbook + get_range) | 0.008 | 0.062 |
| Read to rows | ElixCee (open_stream) | 0.008 | 0.076 |
| Read to rows | python-calamine | 0.038 | 0.376 |
| Read to rows | openpyxl (read_only) | 0.223 | 2.298 |
| Read to rows | openpyxl | 0.341 | 4.232 |
| Read to polars | ElixCee read_values → polars | 0.013 | 0.119 |
| Read to polars | polars.read_excel (calamine engine) | 0.025 | 0.259 |
| Read to polars | fastexcel → polars | 0.025 | 0.259 |
| Read to pandas | ElixCee read_values → pandas | 0.013 | 0.147 |
| Read to pandas | fastexcel → pandas | 0.024 | 0.252 |
| Read to pandas | pandas.read_excel (calamine engine) | 0.051 | 0.550 |

At 100,000 rows, `read_values` was 9.0× as fast as python-calamine and
`create_stream` was 2.1× as fast as rustpy-xlsxwriter.

## Open, edit, save and reopen

Each library loads the same file, changes A1 and B1, saves with `F_FULLFSYNC`,
renames the result into place and reloads it. Three rounds of ten iterations
after five warmups, every output checked. ClosedXML 0.105.1, openpyxl 3.1.5 with
lxml.

| Fixture | ElixCee p50 / p95 | ClosedXML p50 / p95 | openpyxl p50 / p95 | ClosedXML ÷ ElixCee | openpyxl ÷ ElixCee |
|---|---:|---:|---:|---:|---:|
| small | 5.0 / 5.1 ms | 8.0 / 9.2 ms | 9.1 / 10.2 ms | 1.61× | 1.85× |
| numeric-1000x10 | 6.8 / 7.6 ms | 76.3 / 78.9 ms | 68.7 / 107.0 ms | 11.18× | 10.07× |
| numeric-10000x10 | 20.5 / 22.5 ms | 728.7 / 746.5 ms | 762.9 / 792.8 ms | 35.51× | 37.17× |

The small file is mostly the time the disk takes to confirm the write.

## File operations by version

The native workload above with three builds interleaved: two runs of seven rounds
× three calls (42 samples per build). All three were built with full LTO and one
codegen unit, each with its own locked dependencies.

| Operation | 1.3.2 (s) | 1.10.0 (s) | 1.11.0 (s) | 1.11.0 against 1.3.2, runs 1 / 2 |
|---|---:|---:|---:|---:|
| `reader::read_values` | 0.0237 | 0.0232 | 0.0234 | −1.2% / −1.2% |
| `Vm::load_workbook_file` + `read_rect` | 0.0511 | 0.0504 | 0.0504 | −2.2% / −0.8% |
| Open, edit `A1`, save | 0.0778 | 0.0774 | 0.0775 | −0.6% / −0.2% |
| Write through `Vm` | 0.0964 | 0.0956 | 0.0978 | +1.6% / +1.4% |
| `XlsxStreamWriter` | 0.0421 | 0.0424 | 0.0424 | +1.3% / +0.3% |

## VBA, recalculation and formats by version

Python, 20,000 rows × 6 columns, five rounds with the versions alternating and two
samples each (10 per version); medians. VBA times include parsing the macro. 1.3.2
and 1.10.0 are the PyPI wheels and 1.11.0 is a local release build, so differences
of a few percent are not evidence of a source change.

| Operation | 1.3.2 (ms) | 1.10.0 (ms) | 1.11.0 (ms) | 1.11.0 against 1.3.2 |
|---|---:|---:|---:|---:|
| Loop: read, compute, write 20,000 cells | 10.5 | 8.7 | 9.0 | 1.2× |
| Read range to array, loop, write back | 15.3 | 10.1 | 10.3 | 1.5× |
| Dictionary totals by name | 14.6 | 11.5 | 11.7 | 1.2× |
| WorksheetFunction.SumIf × 300 | 156.2 | 2.9 | 2.9 | 53.5× |
| Application.VLookup × 1,000 | 9.4 | 9.2 | 9.4 | 1.0× |
| Range.Find × 500 | 50.0 | 2.2 | 2.2 | 22.8× |
| Range.Sort | 7.2 | 7.0 | 7.1 | 1.0× |
| Range.Copy × 10 | 118.5 | 138.2 | 48.6 | 2.4× |
| Delete matching rows, bottom up | 411.0 | 181.6 | 50.4 | 8.2× |
| Insert 1,000 rows | 443.6 | 140.1 | 36.1 | 12.3× |
| Format cells one by one | 3.2 | 2.8 | 2.8 | 1.1× |
| Write 5,000 formulas, then Calculate | 7.3 | 6.9 | 8.5 | 0.9× |
| Recalculate 44,000 formulas | 602.7 | 572.5 | 29.4 | 20.5× |
| Save .xlsx | 18.2 | 17.5 | 16.9 | 1.1× |
| Load .xlsx | 13.2 | 13.0 | 13.1 | 1.0× |
| Save .xlsb | not supported | 51.5 | 45.1 | — |
| Load .xlsb | no file to load | 15.6 | 16.6 | — |
| Save .ods | 49.6 | 47.4 | 48.0 | 1.0× |
| Load .ods | 96.2 | 88.5 | 58.8 | 1.6× |

- Each version loads the file it saved itself. 1.3.2 could not save `.xlsb`, so it
  had none to load.
- Writing 5,000 formulas one by one took 8.5 ms against 6.9 ms in 1.10.0. Whether
  the source or the build causes this has not been checked.

[The operations](../../compat/benchmarks/vba_operations.py)

## Recalculation, compared with LibreOffice

The workbook of the [January 1 comparison](competitors-2027-01-01.md#recalculation-compared-with-libreoffice):
20,000 rows with 44,000 formulas, read, calculated and written as CSV. Median of
five runs.

| Engine | Seconds |
|---|---:|
| ElixCee 1.11.0 | 0.09 |
| LibreOffice 26.2 (headless, including process start) | 1.09 |

LibreOffice's time includes starting its process, so this is not a comparison of
the calculation engines alone.

## Headless VBA from the command line

CLI wall time from process start to exit (load, VBA, calculation, save), five
warmups and 20 samples per workflow, p50 / p95 in milliseconds. The versions ran
one after another, not interleaved. All ten manifest cases passed the local
verifier on both.

| Workflow | 1.3.2 | 1.11.0 |
|---|---:|---:|
| `headless-transfer-and-recalculate` | 48.3 / 53.4 | 45.0 / 53.3 |
| `byref-alias-and-optional` | 43.7 / 51.9 | 44.1 / 49.8 |
| `headless-table-sort-filter-find` | 45.1 / 51.7 | 48.7 / 52.1 |
| `headless-object-aliases` | 43.0 / 49.7 | 47.9 / 54.4 |
| `headless-range-value2-transfer` | 46.4 / 53.4 | 44.4 / 52.3 |
| `accounting-journal-totals-by-account` | 44.8 / 55.1 | 44.6 / 54.8 |
| `accounting-budget-vs-actual` | 44.6 / 55.3 | 44.7 / 53.4 |
| `accounting-department-rollup` | 44.1 / 53.8 | 45.7 / 53.0 |
| `accounting-budget-report-print-setup` | 46.3 / 53.4 | 47.4 / 54.8 |

These workflows are small, and neither version was consistently faster.

## XLSX to Parquet

PyArrow 27.0.0, eight columns, Snappy, one warmup and 20 runs per method.

| Data rows | Method | Median (s) | p95 (s) | Peak RSS (MiB) |
|---:|---|---:|---:|---:|
| 10,000 | List | 0.342 | 0.346 | 122.6 |
| 10,000 | Batch | 0.353 | 0.361 | 120.0 |
| 100,000 | List | 2.113 | 2.129 | 171.2 |
| 100,000 | Batch | 2.243 | 2.262 | 121.4 |

At 100,000 rows the batch path used 29% less peak memory and took 6.2% longer at
the median.

## Java and JavaScript on Linux

The native workload on a shared Linux VM (4 vCPU Intel Xeon 2.80 GHz), OpenJDK 21,
Node.js 22.24, three rounds of three calls. Apache POI 6.0.0, FastExcel 0.20.4,
ExcelJS 4.4.0, SheetJS 0.20.3. Do not compare these times with the Apple M4 tables.

| Operation | Library or API | Median (s) | Sample range (s) | Peak RSS (MiB) | Output (MB) |
|---|---|---:|---:|---:|---:|
| Read | ElixCee `read_values` | 0.121 | 0.090–0.152 | 73 | — |
| Read | ElixCee `Vm::load_workbook_file` + `read_rect` | 0.222 | 0.178–0.252 | 104 | — |
| Read | ElixCee `read_workbook` | 0.346 | 0.299–0.385 | 140 | — |
| Read | calamine | 0.531 | 0.500–0.562 | 84 | — |
| Read | FastExcel (Java) | 0.761 | 0.676–0.914 | — | — |
| Read | Apache POI event API (Java) | 1.259 | 1.173–1.791 | — | — |
| Read | ExcelJS streaming (Node.js) | 2.908 | 2.787–3.160 | — | — |
| Read | SheetJS (Node.js) | 3.310 | 3.227–3.562 | — | — |
| Read | Apache POI XSSF (Java) | 4.913 | 4.361–5.875 | — | — |
| Write | ElixCee `XlsxStreamWriter` | 0.123 | 0.101–0.216 | 16 | 4.98 |
| Write | ElixCee `Vm` | 0.289 | 0.265–0.322 | 141 | 5.10 |
| Write | FastExcel (Java) | 0.602 | 0.551–0.761 | — | 4.58 |
| Write | rust_xlsxwriter | 1.055 | 1.038–1.129 | 122 | 4.38 |
| Write | ExcelJS streaming (Node.js) | 1.962 | 1.857–2.132 | — | 5.77 |
| Write | Apache POI SXSSF (Java) | 1.963 | 1.878–2.073 | — | 4.29 |
| Write | SheetJS (Node.js) | 4.068 | 3.924–4.349 | — | 11.81 |
| Write | Apache POI XSSF (Java) | 10.332 | 9.307–11.912 | — | 4.35 |
| Edit | ElixCee `Vm` | 0.299 | 0.282–0.382 | 104 | 5.11 |

ElixCee read values 6.3× as fast as Java FastExcel, the fastest other library here
after calamine, and streamed writes 4.9× as fast.

## Not measured

Microsoft Excel was not measured. Aspose.Cells and other commercial libraries were
not measured.

## Related results

- [pandas](../pandas.md#speed): `elixcee.pandas` against pandas with openpyxl.
- [MCP servers](../mcp-comparison.md): `elixcee-mcp` against excel-mcp-server.

## Reproduce

Run from a checkout of `v1.11.0` plus the scripts in `compat/benchmarks`, after the
dependency setup in the [December 9 report](fastest-2026-12-09.md#reproduce). The
exact commands for every suite are in
[the run record](raw-1.11.0/env-1.11.0.txt).

```sh
python3 -I compat/benchmarks/rust-native/run.py --rows 100000 --rounds 3 --repeat 3 \
    --dotnet "$(command -v dotnet)" --js --json rust-native.json
python -I compat/benchmarks/python_libraries.py --rows 10000 100000 --repeat 5 \
    --json python-libraries.json
python3 -I compat/benchmarks/vba_operations.py --rounds 5 --json vba-operations.json \
    v1.10.0=/path/to/old/venv/bin/python v1.11.0=/path/to/new/venv/bin/python
python -I compat/benchmarks/pandas_speed.py --repeat 5 --json pandas.json
python -I compat/benchmarks/libreoffice_recalc.py --repeat 5 --json libreoffice.json
```
