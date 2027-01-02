# Measurement index

Dated evidence records, not current API specifications. Each report's source,
fixture, host, and scope limit its conclusions. Open work belongs in the
[roadmap](../../ROADMAP.md); cross-library comparisons are in
[workbook benchmarks](../benchmarks/README.md).

## ElixCee 1.11.0

- [VBA operations, recalculation and file formats](../benchmarks/release-1.11.0-2027-01-02.md#vba-recalculation-and-formats-by-version)
  in 1.3.2, 1.10.0 and 1.11.0.
- [Headless VBA workflow timings](../benchmarks/release-1.11.0-2027-01-02.md#headless-vba-from-the-command-line)
  and [XLSX-to-Parquet measurements](../benchmarks/release-1.11.0-2027-01-02.md#xlsx-to-parquet).

## ElixCee 1.3.2 on Apple M4

- [Headless VBA workflow timings](../benchmarks/release-1.3.2-2026-12-26.md#headless-vba)
  for 1.2.2, 1.3.2 and `main`.
- [XLSX-to-Parquet measurements](../benchmarks/release-1.3.2-2026-12-26.md#xlsx-to-parquet).
- [Same-run comparison of 1.2.2, 1.3.2 and `main`](../benchmarks/release-1.3.2-2026-12-26.md#122-132-and-main-in-one-run).

## ElixCee 1.2.2 on Apple M4

- [Headless VBA workflow timings](../benchmarks/release-1.2.2-2026-12-21.md#headless-vba)
  include startup through save and process exit for nine workflows.
- [XLSX-to-Parquet measurements](../benchmarks/release-1.2.2-2026-12-21.md#xlsx-to-parquet)
  cover batch and full-list export at 10,000 and 100,000 rows.
  [Development measurements](tabular-parquet-2026-12-20.md) record earlier runs.

## Before 1.3.0

- [1.2.2 → `main`, 2026-12-22](unreleased-1.2.2-to-main-2026-12-22.md): the same
  1M-cell workload with 1.2.2, `main`, and `main` with full LTO.

## VM and writer

- [VM hot paths, 2026-09-05](vm-hotpath-optimization-2026-09-05.md): tile cache, write paths, threshold calibration.
- [G5 large hot paths, 2026-09-10](g5-large-hotpath-2026-09-10.md): same-binary cached append and dirty-closure comparisons.
- [G5 paired v1.0.5 comparison, 2026-09-10](g5-paired-v1.0.5-2026-09-10.md): 100k/400k/1M same-fixture before/after measurements, all above the 1.2x target.
- [1.05x performance follow-up, 2026-09-11](performance-105-2026-09-11.md): reader/load-path and worksheet-save optimizations with 100k/400k strict pairs and a bounded 1M supporting run.
- [Formula oracle local rerun, 2026-09-10](formula-oracle-local-2026-09-10.md): eight arithmetic LibreOffice cases, all timeout and therefore not comparable.
- [Formula-only independent oracle, 2026-09-10](formula-independent-oracle-2026-09-10.md): 94 direct XLSX formula probes, 85/85 paired matches, and 9 explicitly skipped unsupported probes.
- [Formula oracle follow-up probe, 2026-09-10](formula-independent-oracle-probe-2026-09-10.md): `ROWS`/`COLUMNS` gap discovery and paired repair evidence.
- [Formula oracle expansion, 2026-09-10](formula-independent-oracle-expansion-2026-09-10.md): 155 probes, 118/118 LibreOffice-comparable matches, including multi-column LINEST/LOGEST/TREND/GROWTH projections, and explicit build-specific skips for newer statistical and conversion names.
- [Excel function coverage inventory, 2026-09-10](formula-coverage-inventory-2026-09-10.md): 481 official function-table names, zero missing after the explicit external-service boundary, and 534 elixcee dispatch literals including aliases and explicit boundaries.
- [Formula dirty propagation, 2026-09-05](formula-dirty-calibration-2026-09-05.md): dirty/full equivalence, matrix, p50/p95, resources.
- [Writer streaming follow-up, 2026-09-05](writer-streaming-follow-up-2026-09-05.md): worksheet sink and passthrough clone reduction; remaining whole-ZIP work.
- [Writer streaming, 2026-09-07](writer-streaming-2026-09-07.md): release-wheel append and transaction-batched normal-VM RSS rerun through one million rows.
- [Writer input calibration, 2026-09-09](writer-input-calibration-2026-09-09.md): XML escaping and one-MiB Python input RSS calibration.
- [Python date1904 contract, 2026-09-10](python-date1904-2026-09-10.md): isolated local wheel verification of metadata load and save preservation.
- [Append writer RSS rerun, 2026-09-10](writer-rss-rerun-2026-09-10.md): isolated 100k/250k/1M-row RSS and semantic-output verification.
- [Normal VM writer RSS rerun, 2026-09-10](writer-rss-normal-fresh-rerun-2026-09-10.md): retained-model RSS boundary at 100k/250k/1M rows.
- [G2d object editing, 2026-09-09](g2d-object-editing-2026-09-09.md): bounded Chart-series and worksheet-backed Pivot-source edit verification.
- [VBA runtime safety, 2026-09-09](vba-runtime-safety-2026-09-09.md): default rejection and structured diagnostics for Save/Close external effects.
- [VBA event dispatch, 2026-09-09](vba-event-dispatch-2026-09-09.md): explicit event execution, EnableEvents, and re-entry suppression.
- [VBA corpus local regression, 2026-09-10](vba-corpus-local-2026-09-10.md): 581 generated scenarios, all explained with no mismatch or unexplained outcome.
- [VBA diagnostic corpus measurement, 2026-09-11](vba-diagnostic-corpus-2026-09-11.json): versioned five-case runner timing and host metadata; not a cross-library or Excel-oracle benchmark.
- [Writer streaming measurement, 2026-09-11](writer-streaming-2026-09-11.md): current-wheel macOS append RSS and semantic-output checks for 100,000 and 250,000 rows.
- [Self-contained local gates, 2026-09-11](local-gates-2026-09-11.md): current-host Rust, fuzz, package, WASM, and browser gate results.
- [Microsoft Excel formula oracle, 2026-09-11](formula-excel-oracle-2026-09-11.md): 39 real Excel formula probes compared with the current source/evaluator regressions, including coercion, Empty/Error, mixed-type aggregates, dynamic-array, and array-Error boundaries.
- [HyperFormula dynamic-array oracle, 2026-09-11](formula-hyperformula-dynamic-2026-09-11.json): fixed HyperFormula 3.4.0 probes for VSTACK/HSTACK/UNIQUE/SORT/XIRR; separate from Excel and LibreOffice evidence.
- [G6 readiness, 2026-09-11](g6-readiness-2026-09-11.md): current evidence audit and explicit remaining gates; not a completion sign-off.
- [V8 VM baseline, 2026-09-12](v8-vm-2026-09-12.md): 10,000-row `For`/cell-write execution on v1.0.12.
- [V8 cancellation hot path, 2026-09-12](v8-hotpath-regression-2026-09-12.md): regression check of the writer's cancellation flag against v1.0.12.
- [V8 old-version regression, 2026-09-12](v8-old-version-regression-2026-09-12.md): v1.0.11 and v1.0.12 load→edit→save→reload.
- [V6 Python workflow self-check, 2026-09-12](v6-python-workflow-2026-09-12.md): the workflow manifest run through the Python binding.
- [Excel for Mac oracle, 2026-11-28](excel-mac-oracle-2026-11-28.md): first valid runner results; 30/30 comparable formula probes match, 10/10 edited fixtures reopen without repair, including created charts.
- [Excel for Mac VBA oracle, 2026-11-28](excel-mac-vba-oracle-2026-11-28.md): first VBA run inside Excel; 345 of 386 semantics cases match elixcee, with the elixcee bugs and missing built-ins found.
- [Release speed v1.0.12–v1.0.15, 2026-11-28](release-speed-1.0.12-1.0.15-2026-11-28.md): four release binaries in one equal-workbook run on a noisy Linux container; no consistent regression, v1.0.15 1.2–1.8 MiB lower peak RSS at 10000×10.

## Reader and release validation

- [Optimization, 2026-09-04](reader-optimization-2026-09-04.md): reader→VM ownership and parsing changes.
- [Large inputs](reader-large-2026-09-03.md), [mixed density](reader-mixed-2026-09-03.md), [density / sheet count](reader-density-sheets-2026-09-03.md).
- [Resource reclamation](reader-reclamation-2026-09-03.md), [in-process soak](reader-inprocess-soak-2026-09-03.md), [mutation/write soak](reader-write-release-soak-2026-09-03.md).
- [Release-binary calibration](reader-release-2026-09-03.md), [signals / cancellation](reader-signal-2026-09-03.md).

The grouped reader records above are dated 2026-09-03. Raw JSON stays beside its
report; missing platform evidence is not implied by a successful macOS run.
[Documentation map](../README.md)
