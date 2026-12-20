# XLSX to Parquet measurement, 2026-12-20

This local run measures the uncommitted implementation on macOS 27.2.1 ARM64,
Python 3.13.6, PyArrow 24.0.0 and DuckDB 2.0.1. The debug-profile wheel used
for every measured subprocess had SHA-256
`9e7ebec9231b9cf5abdbbc37456a0f931eaeb6a4437cd986b42305a8d080e136`.
This is a local measurement, not a three-OS or release-wheel result.

`scripts/measure-tabular-parquet.py` generated eight-column workbooks with
10,000 and 100,000 data rows, unique string IDs, 100 group labels, a 10% null
rate in the group column and six integer columns. Both methods used the same
worksheet reader and PyArrow's default Snappy compression. The baseline
materialized all rows before creating Arrow arrays. The batch method called
`xlsx_to_parquet` with its default 4,096-row batches and also checked schema
and individual cell types. Each method ran once as a warmup and 20 times in
separate processes. Timing excludes Python and PyArrow imports. Peak RSS is
the maximum process peak reported by `getrusage` across the 20 runs.

| Data rows | Method | Median seconds | p95 seconds | Peak RSS MiB |
|---:|---|---:|---:|---:|
| 10,000 | List | 0.454 | 0.458 | 120.4 |
| 10,000 | Batch | 0.483 | 0.575 | 119.2 |
| 100,000 | List | 3.193 | 4.291 | 168.7 |
| 100,000 | Batch | 3.345 | 3.470 | 119.8 |

For 100,000 rows, batch peak RSS was 71.0% of the baseline and batch p95 was
80.9% of baseline. Both meet the plan's initial 80% RSS and 120% p95 targets
for this case. The 10,000-row batch p95 was 125.4% of baseline. Individual
samples are in `tabular-parquet-2026-12-20.json`; p95 is the 19th ordered
sample. Recalculation, unusually wide rows, other compression settings and
other operating systems were not measured here.

## Follow-up after interchange fixes

The same benchmark was rerun after ISO date handling, input-file lifetime and
timestamp validation changes. All subprocesses used a single Python 3.13
debug-profile wheel with SHA-256
`9c2a3a314de49ef42fbbd6710735114cce86911cc3e16d9fc4ae40addb2c3371`.
Some brief regression tests ran concurrently with the timing; no builds ran
during the measurement. The dataset, warmups, sample count and methods match
the first run.

| Data rows | Method | Median seconds | p95 seconds | Peak RSS MiB |
|---:|---|---:|---:|---:|
| 10,000 | List | 0.449 | 0.459 | 120.8 |
| 10,000 | Batch | 0.470 | 0.480 | 118.9 |
| 100,000 | List | 3.180 | 3.204 | 168.7 |
| 100,000 | Batch | 3.313 | 3.360 | 120.3 |

At 100,000 rows, batch peak RSS was 71.3% of baseline and p95 was 104.9% of
baseline, meeting the plan's initial limits in this environment. Individual
samples are in `tabular-parquet-2026-12-20-v2.json`.

## Initial native formula metadata implementation

With native formula metadata enabled on every row, the 100,000-row batch
median rose from 3.313 to 6.049 seconds and p95 rose from 3.360 to 6.090
seconds compared with the preceding run. Its peak RSS was 120.2 MiB, or
71.2% of the same-run list baseline, and its p95 was 99.9% of that baseline.
The same-run list median and p95 were 5.908 and 6.098 seconds. The comparison
to the preceding run identifies a substantial absolute-time regression even
though the relative memory and p95 targets passed. The wheel SHA-256 was
`b3db079849b6784ce76540751ecd0325e19d4ee618f0973199a9dbc54c181712`.
All 20 samples per case are in `tabular-parquet-2026-12-20-v3.json`.
The implementation was subsequently changed to avoid formula parsing when
the sheet has no formulas and to skip rows without formula elements.

After that change, the 100,000-row batch median was 4.260 seconds, p95 was
4.384 seconds, and peak RSS was 120.4 MiB. The same-run list baseline had a
3.653-second median, 4.065-second p95, and 168.9 MiB peak RSS. Both relative
targets passed, but the batch median remained 28.6% slower than the earlier
3.313-second run. Per-row metadata extraction was subsequently skipped for
sheets with neither formulas nor ISO date cells. This intermediate wheel's
SHA-256 was `1958e8d0c38cc5bed0a58e48aa735af0acb670d998e76fecbfcb8283b484ff93`.
Samples are in `tabular-parquet-2026-12-20-v4.json`.

## Native metadata with conditional extraction

After skipping metadata conversion when the requested sheet has neither
formulas nor ISO date cells, the 100,000-row batch median was 3.377 seconds,
p95 was 3.652 seconds, and peak RSS was 120.5 MiB. The list baseline's median
was 3.246 seconds, p95 was 3.618 seconds, and peak RSS was 169.4 MiB. Batch
peak RSS was 71.1% of baseline and p95 was 100.9%, meeting both relative
targets. The batch median was 1.9% above the earlier 3.313-second result.
The measured workbook contains no formulas, so this does not measure the
cost of extracting formula metadata on formula-heavy sheets. The wheel's
SHA-256 was `9b933208bc8a786b688554300fd0b68951e326a9d9829a5ff4c05a60f77111a9`.
All samples are in `tabular-parquet-2026-12-20-v5.json`.

## Cancellation-aware conversion

The conversion was measured again after adding cancellation checks. For
100,000 rows, batch median was 3.378 seconds, p95 was 3.420 seconds and
peak RSS was 120.3 MiB. The list baseline median was 3.239 seconds, p95 was
3.251 seconds and peak RSS was 168.7 MiB. Batch peak RSS was 71.3% of the
baseline and p95 was 105.2%, within both planned limits. Short regression
tests ran concurrently with part of this measurement. The tested wheel
SHA-256 was `56864eaf031a89817c869a71701c9452994e848bef6980e7024c9985f2285e12`.
Samples are in `tabular-parquet-2026-12-20-v6.json`.
After this measurement, the reader's EOF handling was changed to close the
source archive before reporting completion. The following run includes that
change.

## Final reader EOF handling

The final implementation was measured with the same dataset, warmups and
20-process sample count, using debug-profile wheel SHA-256
`47f4cf7b89d1bfe82de8ae8473af05e0793c9511e40117385c926dd9275786ac`.
Brief CI status checks and a Python dependency-guidance check ran concurrently;
no local build ran during the measurement.

| Data rows | Method | Median seconds | p95 seconds | Peak RSS MiB |
|---:|---|---:|---:|---:|
| 10,000 | List | 0.475 | 0.509 | 121.7 |
| 10,000 | Batch | 0.473 | 0.501 | 118.8 |
| 100,000 | List | 3.236 | 3.315 | 168.7 |
| 100,000 | Batch | 3.384 | 3.565 | 120.3 |

At 100,000 rows, batch peak RSS was 71.3% of the list baseline and p95 was
107.6% of baseline, meeting both initial targets on this machine. Raw samples
are in `tabular-parquet-2026-12-20-v7.json`. As above, this data has no
formulas, and the results do not establish performance on other platforms.

## Recalculation path

The same wheel and generated workbooks were measured separately using
`--runs 1 --modes recalculate`. The workbook has values and no formula cells,
so this measures the memory cost of loading the VM and invoking recalculation,
not the cost of evaluating formulas. Each size had one warmup and one measured
process. The 10,000-row case took 0.549 seconds and peaked at 136.8 MiB. The
100,000-row case took 4.057 seconds and peaked at 237.1 MiB. One sample cannot
establish a p95. Raw results are in
`tabular-parquet-recalculate-2026-12-20.json`.
