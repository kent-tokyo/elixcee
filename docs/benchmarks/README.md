# Workbook benchmark index

These are dated local measurements, not universal library rankings.
Each report records its own baseline, versions, timing/durability policy,
validation, raw samples, and limitations. The current source may be newer.

| Report (2026-12-09) | What it establishes |
|---|---|
| [Fastest Rust/Python/Java/.NET/JS libraries](fastest-2026-12-09.md) | 1M cells vs calamine, rust_xlsxwriter, umya-spreadsheet, Java FastExcel, Apache POI, SheetJS, ExcelJS (native) and python-calamine, fastexcel, polars, rustpy-xlsxwriter, XlsxWriter, PyExcelerate, openpyxl (Python): fastest values reader (2.0× calamine, 2.1× Java FastExcel, 2.5× python-calamine) and streaming writer (5.5× rust_xlsxwriter, 2.6× Java FastExcel, 2.6× rustpy-xlsxwriter); on an Apple M4 also 1.7× Sylvan (fastest .NET reader) and 3.2× MiniExcel; in-memory `Vm` write only level with rust_xlsxwriter on Linux (1.8× faster on M4) |

| Report (2026-11-28) | What it establishes |
|---|---|
| [Python libraries](python-libraries-2026-11-28.md) | Python-level read/write vs openpyxl, XlsxWriter, python-calamine on 1.1M cells: fastest writer (3.4× XlsxWriter, 4.5–6.5× openpyxl); reads 2.7× faster than openpyxl `read_only`, 2× slower than calamine |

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

Read the raw JSON linked by each report. A ratio of medians is not the median of
paired speedups; p95 and output equivalence matter alongside median time.
A rounded 1.196× is not a strict 1.2× success. One million cells split across four
sheets does not establish a one-million-cell single-sheet capacity.

The initial, corrected, intermediate, and regression samples are all retained.
Native durable-save results do not establish Python wrapper throughput, JS writer
performance, full Excel compatibility, or superiority on unmeasured workbooks.

[Internal performance/calibration records](../measurements/README.md) ·
[Roadmap](../../ROADMAP.md) · [Documentation map](../README.md)
