# ElixCee benchmarks

These are dated local measurements, not universal library rankings.
Each report records its own baseline, versions, timing/durability policy,
validation, raw samples, and limitations. The current source may be newer.

## Which report to use

| Question | Report | elixcee version |
|---|---|---|
| How fast is it, and how does it compare with Python, Rust, .NET and JavaScript libraries? | [1.11.0 on Apple M4](release-1.11.0-2027-01-02.md) | 1.11.0 |
| What about Java libraries? | [Java and JavaScript on Linux](release-1.11.0-2027-01-02.md#java-and-javascript-on-linux) | 1.11.0 |
| What got faster since 1.3.2? | [VBA, recalculation and formats](release-1.11.0-2027-01-02.md#vba-recalculation-and-formats-by-version), [file operations](release-1.11.0-2027-01-02.md#file-operations-by-version) | 1.3.2, 1.10.0, 1.11.0 |
| How does open-edit-save compare with ClosedXML and openpyxl? | [Open, edit, save and reopen](release-1.11.0-2027-01-02.md#open-edit-save-and-reopen) | 1.11.0 |
| `@elixcee/xlsx`, SheetJS and ExcelJS on one file; `formatBatch`; WASM size | [JavaScript libraries](js-libraries-2027-01-02.md) | main, 2027-01-02 |
| How does recalculation compare with LibreOffice? | [Recalculation](release-1.11.0-2027-01-02.md#recalculation-compared-with-libreoffice) | 1.11.0 |
| How does it compare inside pandas? | [pandas](../pandas.md#speed) | 1.11.0 |
| How does the MCP server compare? | [elixcee-mcp and excel-mcp-server](../mcp-comparison.md) | elixcee-mcp 0.1.15 |

[main after 1.12.0](main-1.12.0-2027-01-03.md) was checked against 1.11.0 for regressions.

The other reports below are kept as history. Large-workbook reads, writes and
edits have been reworked since 1.0.18, so older elixcee times do not describe
current versions.

## Run a benchmark

Run these commands from the repository root. Use the source revision and dependency
versions in the dated report when reproducing a published result. To measure a
local change through Python, build with `maturin develop --release` in a dedicated
virtual environment and check the loaded module with
`python -I -c 'import elixcee; print(elixcee.__file__)'`.

| What to measure | How to run it | Reference |
|---|---|---|
| XLSX read and write across Python libraries | `python -I compat/benchmarks/python_libraries.py --rows 10000 100000 --repeat 3 --json python-libraries.json` | [Dependency setup and comparison method](fastest-2026-12-09.md#reproduce) |
| XLSX read and write across native Rust libraries | `python3 -I compat/benchmarks/rust-native/run.py --rows 100000 --rounds 3 --json rust-native.json` | [Setup for the optional Java, .NET, and Node.js participants](fastest-2026-12-09.md#reproduce) |
| Two or more elixcee builds against each other | Build the native worker in each checkout, then `python3 -I compat/benchmarks/rust-native/compare_builds.py --json builds.json old=PATH new=PATH` | [Build steps](../measurements/unreleased-1.2.2-to-main-2026-12-22.md#reproduce) |
| VBA, recalculation and file formats in two or more elixcee versions | `python3 -I compat/benchmarks/vba_operations.py --rounds 5 old=VENV/bin/python new=VENV/bin/python` | [Results by version](release-1.11.0-2027-01-02.md#vba-recalculation-and-formats-by-version) |
| `elixcee.pandas` against pandas with openpyxl | `python -I compat/benchmarks/pandas_speed.py --repeat 5` | [pandas](../pandas.md#speed) |
| `elixcee-mcp` against excel-mcp-server | `python compat/mcp-bench/bench.py --elixcee ELIXCEE_MCP --other EXCEL_MCP_SERVER --work DIR --repeat 10` | [MCP comparison](../mcp-comparison.md) |
| Microsoft Excel through xlwings (not yet run) | `python -I compat/benchmarks/excel_xlwings.py --repeat 5`, with Excel closed | [Script](../../compat/benchmarks/excel_xlwings.py) |
| Formula recalculation against LibreOffice | `python -I compat/benchmarks/libreoffice_recalc.py --repeat 5` | [Results](release-1.11.0-2027-01-02.md#recalculation-compared-with-libreoffice) |
| In-process VBA, formula, and worksheet operations | `cargo bench --locked --bench vm_bench`. To run one case, add `-- formula_sum_1000`. | [Criterion benchmark cases](../../benches/vm_bench.rs) |
| Headless VBA workflows through the CLI | `cargo build --locked --release --bin elixcee`, then `python3 -I scripts/benchmark-vba-workflows.py --binary target/release/elixcee --output vba-workflows.json` | [CLI timing and optional RSS sampling](../measurements/v8-vba-workflow-2026-09-12.md) |
| XLSX-to-Parquet batch export versus a full-list baseline | With `pyarrow` installed alongside the local Python build, run `python -I scripts/measure-tabular-parquet.py --runs 20 > tabular-parquet.json` on macOS or Linux. | [Export timing and peak RSS](../measurements/tabular-parquet-2026-12-20.md) |

For a quick Python harness check, use `--rows 100 --repeat 1` with ElixCee,
`openpyxl` and `python-calamine` installed. The harness skips optional libraries
that cannot be imported. Check the JSON `results` for the libraries and operations
that actually ran before interpreting a comparison.

## Dated benchmark reports

| Report (2027-01) | Measured workloads |
|---|---|
| [ElixCee 1.11.0](release-1.11.0-2027-01-02.md) | Rust, Python, .NET, JavaScript and Java libraries, 4 million cells, ClosedXML and openpyxl editing, LibreOffice recalculation, VBA operations, headless VBA and Parquet; 1.3.2, 1.10.0 and 1.11.0 in one run |
| [Comparison with other libraries](competitors-2027-01-01.md) | Rust and Python libraries and LibreOffice on a Linux VM, `main` after 1.10.0 |

| Report (2026-12-26) | Measured workloads |
|---|---|
| [ElixCee 1.3.2 on Apple M4](release-1.3.2-2026-12-26.md) | The 1.2.2 workloads again, plus 1.2.2 / 1.3.2 / `main` in one run |

| Report (2026-12-21) | Measured workloads |
|---|---|
| [ElixCee 1.2.2 on Apple M4](release-1.2.2-2026-12-21.md) | Native Rust and Python XLSX read/write, a Rust open/edit/save round trip, headless VBA workflows, and XLSX-to-Parquet timing and peak RSS |

| Report (2026-12-09) | What it establishes |
|---|---|
| [Fastest Rust/Python/Java/.NET/JS libraries](fastest-2026-12-09.md) | 1M cells vs calamine, rust_xlsxwriter, umya-spreadsheet, Java FastExcel, Apache POI, SheetJS, ExcelJS (native) and python-calamine, fastexcel, polars, rustpy-xlsxwriter, XlsxWriter, PyExcelerate, openpyxl (Python): fastest values reader (2.0× calamine, 2.1× Java FastExcel, 2.5× python-calamine) and streaming writer (5.5× rust_xlsxwriter, 2.6× Java FastExcel, 2.6× rustpy-xlsxwriter); on an Apple M4 also 1.7× Sylvan (fastest .NET reader) and 3.2× MiniExcel; in-memory `Vm` write only level with rust_xlsxwriter on Linux (1.8× faster on M4) |

| Report (2026-11-28) | What it establishes |
|---|---|
| [Python libraries](python-libraries-2026-11-28.md) | Python read/write with 1.0.15 vs openpyxl, XlsxWriter and python-calamine on 1.1M cells: writes 3.5× as fast as XlsxWriter and 5–6× as fast as openpyxl; `read_values` 3.3× as fast as python-calamine, `load_workbook` + `get_range` about level with it. Superseded by the December reports |

| Report (2026-09-11) | What it establishes |
|---|---|
| [ClosedXML / openpyxl / elixcee](workbook-closedxml-2026-09-11.md) | Current-source 1.0.10 comparison on macOS arm64; 2.04–9.36× versus ClosedXML and 2.50–12.19× versus openpyxl across the recorded fixtures |

| Report (2026-09-06) | What it establishes |
|---|---|
| [Large-workbook optimization](workbook-large-speedup-2026-09-06.md) | Latest incremental comparison: 100k / 400k / 1m cells; strict 1.2× target met only at 400k |
| [Preceding 1.2× optimization](workbook-speedup120-2026-09-06.md) | Separate before/after baseline; tiny-workbook target unmet |
| [ClosedXML / openpyxl / elixcee](workbook-closedxml-2026-09-06.md) | Pinned three-library comparison, before the later optimizations; busy-host variability retained |
| [Equal-durability openpyxl comparison](workbook-equal-durable-2026-09-06.md) | Matched F_FULLFSYNC / atomic rename / reload conditions |
| [Initial workbook comparison](workbook-speed-2026-09-06.md) | Historical exploratory result; initial durability mismatch invalidated the fair-comparison claim |

## Record and compare results

Keep the raw samples and command with the source revision, build options,
dependency versions, host, and fixture shape. Record what the timer includes,
such as process startup, value conversion, and save or flush, along with the
output validation. Compare runs on the same host with the same fixture, work
inside the timed interval, and output guarantees. Label which estimator you
used for speedup and include p95 and peak RSS when the harness measures them.

Read the raw JSON linked by each report. Ratios of medians and medians of paired
speedups use different estimators.
A rounded 1.196× is not a strict 1.2× success. One million cells split across four
sheets does not establish a one-million-cell single-sheet capacity.

The initial, corrected, intermediate, and regression samples are all retained.
Native durable-save results do not establish Python wrapper throughput, JS writer
performance, full Excel compatibility, or superiority on unmeasured workbooks.

[Internal performance/calibration records](../measurements/README.md) ·
[Roadmap](../../ROADMAP.md) · [Documentation map](../README.md)
