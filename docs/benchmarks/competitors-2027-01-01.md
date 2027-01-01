# Comparison with other libraries, January 1, 2027

> The [1.11.0 report](release-1.11.0-2027-01-02.md) repeats these workloads on an Apple M4 with
> the released version and adds .NET, JavaScript and Java libraries.

Measured on a shared Linux VM (4 vCPU Intel Xeon 2.10 GHz, 15 GiB), with
`main` after 1.10.0. Versions and every sample are in
[`python-libraries-2027-01-01.json`](python-libraries-2027-01-01.json) and
[`rust-native-2027-01-01.json`](rust-native-2027-01-01.json). These are local
measurements of a few workloads, not a general ranking.

## Python, 100,000 rows x 10 columns

Median of 3 runs. elixcee 1.10.0, openpyxl 3.1.5, XlsxWriter 3.3.8,
python-calamine 0.12.0, fastexcel 0.22.0, Python 3.13.

| Operation | Library | Seconds |
|---|---|---:|
| write | elixcee `create_stream` | 0.27 |
| write | elixcee `Vm.set_range` | 0.39 |
| write | XlsxWriter (`constant_memory`) | 3.79 |
| write | XlsxWriter | 4.11 |
| write | openpyxl (`write_only`) | 6.57 |
| write | openpyxl | 8.10 |
| read | elixcee `read_values` | 0.10 |
| read | elixcee `open_stream` | 0.11 |
| read | elixcee `load_workbook` + `get_range` | 0.18 |
| read | python-calamine | 0.66 |
| read | openpyxl (`read_only`) | 3.77 |
| read | openpyxl | 8.91 |
| to pandas | elixcee `read_values` | 0.31 |
| to pandas | fastexcel | 0.48 |
| to pandas | `pandas.read_excel` (calamine engine) | 1.02 |

## Rust, 100,000 rows x 10 columns

Median of 3 rounds of 3 runs, each library in its own process.
calamine 0.40.0, rust_xlsxwriter 0.105.0, umya-spreadsheet 4.0.0-beta.1.

| Operation | Library | Seconds | Peak RSS (MiB) | Output (MB) |
|---|---|---:|---:|---:|
| read | elixcee `read_values` | 0.077 | 74 | |
| read | elixcee `load_workbook` | 0.154 | 106 | |
| read | elixcee `read_workbook` | 0.234 | 142 | |
| read | calamine | 0.360 | 84 | |
| read | umya-spreadsheet | 3.209 | 355 | |
| write | elixcee stream | 0.070 | 16 | 4.98 |
| write | elixcee | 0.194 | 142 | 5.10 |
| write | rust_xlsxwriter (`low_memory`) | 0.748 | 16 | 4.30 |
| write | rust_xlsxwriter (`constant_memory`) | 0.785 | 16 | 4.26 |
| write | rust_xlsxwriter | 0.823 | 122 | 4.38 |
| write | umya-spreadsheet | 3.132 | 349 | 4.43 |
| edit | elixcee | 0.203 | 112 | 5.11 |
| edit | umya-spreadsheet | 4.339 | 389 | 4.43 |

elixcee writes larger files than rust_xlsxwriter (about 15% here), and its
full in-memory `read_workbook` and write use more memory.

## Recalculation, compared with LibreOffice

20,000 rows with 44,000 formulas (arithmetic, `IF`, and 2,000 each of `SUMIF`
and `VLOOKUP`). Each run reads the file, calculates and writes CSV. Median of
5 runs:

| Engine | Seconds |
|---|---:|
| elixcee | 0.32 |
| LibreOffice 24.2 (headless, including process start) | 0.83 |

Reproduce with `python -I compat/benchmarks/libreoffice_recalc.py --repeat 5`.
This workbook first showed elixcee behind LibreOffice (1.32 s): the dependency
graph grew with every `VLOOKUP` over the formula column. That was fixed in
[#317](https://github.com/kent-tokyo/elixcee/pull/317) before these numbers
were taken.

## Not measured

ClosedXML needs .NET, which this machine does not have; the last comparison is
[September 11](workbook-closedxml-2026-09-11.md). Microsoft Excel was not
measured.
