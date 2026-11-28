# Python XLSX libraries: elixcee / openpyxl / XlsxWriter / python-calamine

Local measurement date: 2026-11-28. **Shared cloud container, not a dedicated
host.** Raw samples: [python-libraries-2026-11-28.json](python-libraries-2026-11-28.json).
Script: [compat/benchmarks/python_libraries.py](../../compat/benchmarks/python_libraries.py).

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
| **elixcee** `Vm.set_range` + `save_workbook` | **0.09** | **1.16** |
| elixcee `create_stream` (row by row) | 0.21 | 2.25 |
| XlsxWriter | 0.34 | 4.41 |
| XlsxWriter `constant_memory` | 0.39 | 3.99 |
| openpyxl `write_only` | 0.52 | 5.25 |
| openpyxl | 0.55 | 7.56 |

## Read (seconds, lower is better)

| Library | 10k rows | 100k rows |
|---|---:|---:|
| python-calamine `to_python()` (read only) | **0.07** | **0.82** |
| **elixcee** `load_workbook` + `get_range` | 0.15 | 1.69 |
| elixcee `open_stream` (row by row) | 0.29 | 2.89 |
| openpyxl `read_only` | 0.41 | 4.59 |
| openpyxl | 0.76 | 10.39 |

## What this shows

- Writing 1.1M cells, elixcee is about 3.4× faster than XlsxWriter and 4.5–6.5×
  faster than openpyxl.
- Reading, python-calamine is about 2× faster than elixcee. calamine is a
  read-only value extractor; elixcee's load builds an editable workbook (styles,
  formulas, merges, everything needed to save it again). elixcee reads 2.7×
  faster than openpyxl `read_only` and 6× faster than openpyxl's normal mode.
- elixcee's row-by-row APIs (`create_stream`, `open_stream`) are slower than its
  bulk APIs here, because each row crosses the Python/Rust boundary. Use them for
  memory bounds, not speed.
- An earlier run without lxml installed gave openpyxl 0.73 s / 8.37 s (write)
  and 0.70 s / 9.29 s (read); the ranking was the same.

These are one host's numbers for one workload shape; they say nothing about
formula-heavy, style-heavy or multi-sheet files.
