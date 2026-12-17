# Real-world workbook corpus

Synthetic fixtures show that a feature works; they cannot show which shapes
real files take. This harness runs elixcee over about 3,000 workbooks that
other spreadsheet projects collected from bug reports, plus Japanese and
Taiwanese government statistics files, and records every place where elixcee
crashes, refuses a file, computes a different value from the one Excel saved,
or writes a file that it or openpyxl cannot reopen.

The workbooks are **not** committed. `fetch.sh` downloads them, pinned to a
commit or a SHA-256 checksum. Most are Apache-2.0, MIT or BSD test data; the
license of some government files is not stated (see `cjk-manifest.tsv`). They
are untrusted input: the harness never runs their macros, and VBA source is
only extracted (with oletools) and passed to `elixcee check`.

## Run

```sh
compat/realworld/fetch.sh /tmp/realworld            # ~200 MB
cargo build --release --features legacy-formats \
    --example realworld_check --bin elixcee
python3 compat/realworld/run.py /tmp/realworld results.jsonl --jobs 4
pip install oletools
python3 compat/realworld/vba_check.py /tmp/realworld vba.jsonl
python3 compat/realworld/summarize.py results.jsonl vba.jsonl
```

`run.py` checks each file in its own process with a timeout, so a panic, an
abort or a hang is recorded against that file. For each file it records:

1. `read`: `reader::read_workbook` (values and formulas as saved).
2. `load`: `Vm::load_workbook_file`.
3. `recalc`: `recalculate_all`, then every formula cell is compared with the
   value the producing application cached. Only files saved by Excel (and
   `.xls`/`.xlsb`) are counted, because other writers often cache 0.
4. `save`: a fresh load is saved unchanged and read back; values and
   formulas must survive. The saved copy is also checked with
   `elixcee validate` (errors the source already had are ignored) and opened
   with openpyxl (only when openpyxl opens the source).

`ELIXCEE_REALWORLD_CHECK` and `ELIXCEE_CLI` point the scripts at other
builds, for example to compare two branches.

## Sources

| Source | Files | License |
|---|---:|---|
| apache/poi `test-data` | 821 | Apache-2.0 |
| jmcnamara/XlsxWriter comparison files (saved by Excel) | 1,048 | BSD-2-Clause |
| ExcelDataReader/ExcelDataReader | 406 | MIT |
| ClosedXML/ClosedXML | 385 | MIT |
| tafia/calamine | 195 | MIT |
| exceljs/exceljs | 37 | MIT |
| dtjohnson/xlsx-populate | 30 | MIT |
| python-excel/xlrd | 14 | BSD |
| qax-os/excelize | 9 | BSD-3-Clause |
| Japanese and Taiwanese government statistics (`cjk-manifest.tsv`) | 63 | 政府標準利用規約 2.0 (e-Stat, 41 files); not stated (22) |

After removing duplicates by checksum: 2,974 files (2,174 `.xlsx`, 649
`.xls`, 120 `.xlsb`, 30 `.xlsm`, 1 `.xltx`). The government files are 30
`.xls` and 33 `.xlsx` from e-Stat, 総務省統計局, 厚生労働省, 国土交通省,
内閣府, 文部科学省, 経済産業省, 農林水産省, 東京都, 神奈川県 and 臺灣內政部.
Their hosts are often unreachable from CI or sandboxes; fetch them from a
normal network.

See [RESULTS.md](RESULTS.md) for the latest run.
