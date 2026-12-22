# Python XLSX libraries: elixcee / openpyxl / XlsxWriter / python-calamine

> Measured with elixcee 1.0.15 and superseded by the
> [1.2.2 report](release-1.2.2-2026-12-21.md#python-xlsx).

Local measurement date: 2026-11-28. **Shared cloud container, not a dedicated
host.** Raw samples: [python-libraries-2026-11-28.json](python-libraries-2026-11-28.json).
Script: [compat/benchmarks/python_libraries.py](../../compat/benchmarks/python_libraries.py).
Re-run after `elixcee.read_values` was added.

## Workload

One sheet, a header row plus N rows × 10 columns: integers, floats and short
strings in rotation. Each writer writes the same Python rows; each reader reads
the same openpyxl-written file into Python values. Every written file is read
back with python-calamine and compared with the input, and every reader's
result is compared with the input, so no library can win by doing less.
Median of 3 runs in one process.

Host: Linux x86_64, 4 vCPUs, Python 3.13. elixcee 1.0.15 (main at the time,
release build), openpyxl 3.1.5 with lxml 6.2.0, XlsxWriter 3.3.4,
python-calamine 0.10.0. No file sync after save.

## Write (seconds, lower is better)

| Library | 10k rows (110k cells) | 100k rows (1.1M cells) |
|---|---:|---:|
| **elixcee** `Vm.set_range` + `save_workbook` | **0.14** | **1.21** |
| elixcee `create_stream` (row by row) | 0.20 | 2.57 |
| XlsxWriter `constant_memory` | 0.41 | 4.20 |
| XlsxWriter | 0.42 | 4.55 |
| openpyxl `write_only` | 0.60 | 6.02 |
| openpyxl | 0.61 | 7.58 |

## Read (seconds, lower is better)

| Library | 10k rows | 100k rows |
|---|---:|---:|
| **elixcee** `read_values` (values only) | **0.03** | **0.24** |
| python-calamine `to_python()` (values only) | 0.07 | 0.80 |
| elixcee `load_workbook` + `get_range` (before the load speed-up, see below) | 0.11 | 1.70 |
| elixcee `open_stream` (row by row) | 0.31 | 3.12 |
| openpyxl `read_only` | 0.42 | 5.35 |
| openpyxl | 0.87 | 10.40 |

## What this shows

- Writing 1.1M cells, elixcee is about 3.5× faster than XlsxWriter and 5–6×
  faster than openpyxl.
- Reading values only, `elixcee.read_values` is about 3.3× faster than
  python-calamine on 1.1M cells (0.24 s vs 0.80 s) and returns the same
  values (ints stay `int`). It is a values-only reader like calamine's
  `to_python()`; it gives exactly what `load_workbook(...).get_range(...)`
  gives for the used range.
- `load_workbook` builds an editable workbook (styles, formulas, merges,
  everything needed to save it again). In the table above it was about 2×
  slower than python-calamine. A later change sped up the load path (the byte
  scanner, no intermediate cell map, a bulk `get_range`); in three separate
  back-to-back runs on 100k rows, `load_workbook` + `get_range` took 0.81–0.86 s
  against 0.74–0.83 s for python-calamine, so the two are now about level, and
  about 6× faster than openpyxl `read_only`. Use it when you need to edit,
  recalculate or save.
- elixcee's row-by-row APIs (`create_stream`, `open_stream`) are slower than its
  bulk APIs here, because each row crosses the Python/Rust boundary. Use them for
  memory bounds, not speed.
- The first run of this benchmark (before `read_values` existed) measured
  elixcee `load_workbook` + `get_range` at 1.69 s and python-calamine at 0.82 s
  on 100k rows; the ranking of the other libraries was the same.

These are one host's numbers for one workload shape; they say nothing about
formula-heavy, style-heavy or multi-sheet files.
