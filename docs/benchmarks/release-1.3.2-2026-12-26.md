# ElixCee 1.3.2 benchmarks on Apple M4

Measured on 2026-12-26 (JST) with `v1.3.2`
(`28e6acfbd344c29a61718904e2647066e9a53625`). The host was an Apple M4 with 10
CPU cores and 16 GiB of memory, running macOS 27.2.1 (26B131), Rust 1.100.0 and
Python 3.13.6, on AC power with the desktop in normal use. The suites ran one
after another, each starting with a 1-minute load average below 3. The
workloads use synthetic fixtures, and the timings describe this host and the
listed APIs and settings.

Compare versions with the [same-run comparison](#122-132-and-main-in-one-run),
not with the [1.2.2 report](release-1.2.2-2026-12-21.md): libraries whose version
did not change, such as calamine, also measured faster here than on December 21,
and the VBA workflows measured slower for 1.2.2 itself.

[Versions, hashes, build commands and run log](env-1.3.2-2026-12-26.txt)

## Native Rust XLSX

One sheet with 100,000 data rows, 10 columns, and a header (1,000,010 cells):
integers, floats, and repeated short strings. Three rounds of three timed calls
per library, each library in its own process per round. The method is the one in
the 1.2.2 report. The worker used Cargo's default `release` profile.

| Operation | Library or API | Median (s) | Sample range (s) | Peak RSS (MiB) |
|---|---|---:|---:|---:|
| Read | ElixCee `read_values` | 0.025 | 0.024–0.026 | 74.6 |
| Read | ElixCee `Vm::load_workbook_file` + `read_rect` | 0.051 | 0.049–0.053 | 183.0 |
| Read | ElixCee `read_workbook` | 0.055 | 0.053–0.059 | 141.0 |
| Read | calamine | 0.160 | 0.157–0.165 | 158.2 |
| Read | umya-spreadsheet | 1.327 | 1.313–1.346 | 342.9 |
| Write | ElixCee `XlsxStreamWriter` | 0.043 | 0.042–0.045 | 10.6 |
| Write | ElixCee `Vm` | 0.096 | 0.092–0.101 | 147.6 |
| Write | rust_xlsxwriter | 0.354 | 0.346–0.360 | 135.2 |
| Write | rust_xlsxwriter `low_memory` | 0.369 | 0.357–0.384 | 8.4 |
| Write | rust_xlsxwriter `constant_memory` | 0.375 | 0.365–0.391 | 7.9 |
| Write | umya-spreadsheet | 1.201 | 1.190–1.225 | 324.7 |
| Edit | ElixCee `Vm` | 0.079 | 0.074–0.082 | 155.1 |
| Edit | umya-spreadsheet | 1.855 | 1.850–1.872 | 377.9 |

By median wall time, ElixCee read values 6.4× as fast as calamine and streamed
writes 8.2× as fast as the default rust_xlsxwriter configuration.
umya-spreadsheet is 4.0.0-beta.1 here and 3.1.1 in the 1.2.2 report.

[Samples and dependency versions](rust-native-1.3.2-2026-12-26.json)

## Python XLSX

Five runs per case, with the same library versions as the 1.2.2 report. ElixCee's
Python save and stream close include file synchronization.

| Operation | Library or API | 10,000 rows (s) | 100,000 rows (s) |
|---|---|---:|---:|
| Write | ElixCee `create_stream` | 0.022 | 0.187 |
| Write | ElixCee `Vm.set_range` + save | 0.028 | 0.226 |
| Write | rustpy-xlsxwriter (records) | 0.035 | 0.360 |
| Write | PyExcelerate | 0.199 | 2.050 |
| Write | XlsxWriter `constant_memory` | 0.207 | 2.115 |
| Write | XlsxWriter | 0.193 | 2.188 |
| Write | openpyxl `write_only` | 0.253 | 2.514 |
| Write | openpyxl | 0.274 | 3.162 |
| Read to rows | ElixCee `read_values` | 0.007 | 0.043 |
| Read to rows | ElixCee `load_workbook` + `get_range` | 0.009 | 0.062 |
| Read to rows | ElixCee `open_stream` | 0.010 | 0.108 |
| Read to rows | python-calamine | 0.037 | 0.373 |
| Read to rows | openpyxl `read_only` | 0.227 | 2.307 |
| Read to rows | openpyxl | 0.346 | 4.269 |
| Read to polars | ElixCee `read_values` → polars | 0.014 | 0.120 |
| Read to polars | `polars.read_excel` (calamine engine) | 0.025 | 0.257 |
| Read to polars | fastexcel → polars | 0.024 | 0.258 |
| Read to pandas | ElixCee `read_values` → pandas | 0.014 | 0.151 |
| Read to pandas | fastexcel → pandas | 0.024 | 0.249 |
| Read to pandas | `pandas.read_excel` (calamine engine) | 0.051 | 0.554 |

At 100,000 rows, `create_stream` was 1.9× as fast as rustpy-xlsxwriter, and
`read_values` was 8.7× as fast as python-calamine on the openpyxl-generated input.

[Samples and dependency versions](python-libraries-1.3.2-2026-12-26.json)

## 1.2.2, 1.3.2 and `main` in one run

The native workload above, with the three builds interleaved: two runs of seven
rounds × three calls (42 samples per build). **All three were built with full
LTO and one codegen unit**, so the table shows source changes only. The published
1.2.2 wheels and CLI had no LTO. `main` is `8d0b76bf80f0` (unreleased). The last
two columns give each run's change from 1.2.2.

| Operation | 1.2.2 (s) | 1.3.2 (s) | `main` (s) | 1.3.2, runs 1 / 2 | `main`, runs 1 / 2 |
|---|---:|---:|---:|---:|---:|
| `reader::read_values` | 0.0255 | 0.0236 | 0.0236 | −7.5% / −7.5% | −7.4% / −7.4% |
| `Vm::load_workbook_file` + `read_rect` | 0.0548 | 0.0509 | 0.0506 | −6.9% / −7.6% | −8.0% / −7.3% |
| Open, edit `A1`, save | 0.0815 | 0.0777 | 0.0778 | −4.6% / −5.3% | −4.4% / −5.0% |
| Write through `Vm` | 0.0986 | 0.0942 | 0.0937 | −1.8% / −6.2% | −3.7% / −6.3% |
| `XlsxStreamWriter` | 0.0417 | 0.0424 | 0.0423 | +1.1% / +1.7% | +1.3% / +1.6% |

- Reading, loading and editing were faster in 1.3.2 than in 1.2.2 in both runs;
  stream writing was slightly slower in both.
- `main` measured the same as 1.3.2 for file operations. This workload runs no
  VBA, so it says nothing about the macro speed changes on `main`.

Raw samples: [run 1](builds-run1-1.3.2-2026-12-26.json),
[run 2](builds-run2-1.3.2-2026-12-26.json)

## Headless VBA

CLI wall time from process start to exit (load, VBA, calculation, save), five
warmups and 20 samples per workflow, p50 / p95 in milliseconds. Each binary used
its own checkout's release profile (1.2.2 without LTO). The builds ran one after
another, not interleaved. All ten manifest cases passed the local verifier on
all three.

| Workflow | 1.2.2 | 1.3.2 | `main` |
|---|---:|---:|---:|
| `headless-transfer-and-recalculate` | 42.9 / 51.5 | 47.4 / 53.0 | 44.9 / 53.4 |
| `byref-alias-and-optional` | 47.5 / 52.4 | 44.8 / 51.8 | 45.9 / 52.8 |
| `headless-table-sort-filter-find` | 46.2 / 52.7 | 46.6 / 53.7 | 46.1 / 51.9 |
| `headless-object-aliases` | 46.6 / 52.7 | 49.3 / 52.0 | 46.1 / 52.6 |
| `headless-range-value2-transfer` | 44.2 / 53.5 | 44.1 / 53.9 | 47.8 / 53.5 |
| `accounting-journal-totals-by-account` | 46.9 / 53.4 | 45.7 / 53.0 | 45.3 / 55.3 |
| `accounting-budget-vs-actual` | 45.3 / 51.7 | 46.0 / 53.8 | 45.3 / 52.3 |
| `accounting-department-rollup` | 43.9 / 54.7 | 44.4 / 53.0 | 45.5 / 54.8 |
| `accounting-budget-report-print-setup` | 50.5 / 56.7 | 50.5 / 53.6 | 47.2 / 53.1 |

These workflows are small, and no version was consistently faster. Output bytes
were identical across runs except for the print-setup workflow, on all three.

Samples: [1.3.2](vba-workflows-1.3.2-2026-12-26.json),
[1.2.2](vba-workflows-1.2.2-rerun-2026-12-26.json),
[`main`](vba-workflows-main-2026-12-26.json)

## XLSX to Parquet

PyArrow 24.0.0, eight columns, Snappy, one warmup and 20 runs per method, as in
the 1.2.2 report.

| Data rows | Method | Median (s) | p95 (s) | Peak RSS (MiB) |
|---:|---|---:|---:|---:|
| 10,000 | List | 0.347 | 0.377 | 120.2 |
| 10,000 | Batch | 0.358 | 0.362 | 117.7 |
| 100,000 | List | 2.185 | 2.190 | 168.0 |
| 100,000 | Batch | 2.307 | 2.323 | 119.1 |

At 100,000 rows the batch path used 29% less peak memory and took 5.6% longer at
the median.

[Timing and RSS samples](tabular-parquet-1.3.2-2026-12-26.json)

## Reproduce

Run from a checkout of `v1.3.2` as described in the
[1.2.2 report](release-1.2.2-2026-12-21.md#reproduce). For the same-run
comparison, build the worker in each checkout with full LTO and run
`compat/benchmarks/rust-native/compare_builds.py --rounds 7` with the three
binaries. The exact commands are in [the run record](env-1.3.2-2026-12-26.txt).
