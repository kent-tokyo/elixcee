# Documentation map

Documentation version: **1.3.2**. API/coverage pages describe this version;
dated benchmark records retain their original baseline and source hashes.
The JavaScript browser/Node package is versioned independently and published as
`@elixcee/xlsx`.
The current branch may contain unreleased changes; the published 1.3.2
contract ends at the `[1.3.2]` section of the changelog.
1.3.2 closes crashes from single formulas, speeds up recalculation in macros,
and fixes reference unions and intersections, `WorksheetFunction` over several
areas or sheets, and lossy decimals in `jsonl_to_xlsx`.
1.3.1 stops VBA with unbalanced nested parentheses from hanging the parser,
speeds up lookups, row copies and row insert/delete in macros, and fixes
`WorksheetFunction.Average`/`Min` counting blank cells as 0.
1.3.0 matches real Excel in many more formulas, adds openpyxl-style styles,
charts, tables and write-only mode to `elixcee.openpyxl`, makes recalculation
and VBA much faster, and limits the memory and time that macros and formulas
can use. Some formulas return a different result than in 1.2.2 (see the
changelog).
1.2.2 adds [Parquet and JSON Lines interchange](tabular-interchange.md) for Python.
1.2.1 fixes F.DIST density results, preserves new worksheet error codes on
XLSX save, and moves direct cell formats with sorted rows or columns.
1.2.0 stores a sheet's cells row by row (`CellMap`) and cell text as a
small shared string (`Text`), which cuts load/edit/save time and memory on
large workbooks; both change the Rust API (see the changelog), not Python or
JavaScript. It also fixes reader issues found against Calamine (#157).
1.1.1 made large workbooks faster to read, load and save (worksheets are
scanned while they decompress, grouping/sorting cells runs on threads, and
numbers are written as text faster),
and extends the streaming `RowReader` with styles, number formats, `date1904`,
sheet names and opening from bytes.
1.1.0 added the `elixcee-mcp` MCP server for AI assistants, European-language
number formats and decimal-comma CSV ([docs/european.md](european.md)), VBA
merged cells, full AutoFilter/AdvancedFilter and mid-macro recalculation,
faster loading, saving and streaming row reads (`RowReader`), and fixes found by a corpus of
real-world workbooks. It has two small Rust API changes: `Variant::VbaArray`
and `Variant::Record` hold boxed values, and `TextOptions` has new `decimal`
and `thousands` fields.
1.0.21 let VBA work with other workbooks the host passes in (`Workbooks("Book.xlsx")`,
cross-workbook copies), adds `ListObjects`/`ListRows`/`ListColumns`,
`Range.Validation` and `Range.FormatConditions`, and makes 3D references
follow sheet tab order in the Rust API and WASM.
1.0.20 strengthened Japanese, Chinese and Korean support (furigana handling,
Japanese era and `[DBNum]` number formats, Shift_JIS/GBK/Big5/EUC-KR text,
`ASC`/`JIS`/`StrConv`; see [docs/cjk.md](cjk.md)), detects file formats from
content, adds typed date reads, configurable read limits and a streaming
`RowReader` to the Rust API, 3D references (`SUM(Jan:Mar!B2)`), TSV conversion
and the `elixcee convert` CLI, reports every VBA statement a run skips
(`--fail-on-unsupported`), and fixes many formula hangs, panics and Excel
mismatches found by sweep tests.
Recent maintenance also keeps the Playground rendering and keyboard-binding
layers separate from workbook and writer logic; this is an internal structure
change, not an expansion of the native compatibility contract.

elixcee is a headless Excel workbook automation runtime. Its native contract
covers workbook editing, supported formula recalculation, and data-processing
VBA execution/diagnosis; it is not a VBA-only runner or a complete Excel desktop
replacement.

## Find the right document

| Need | Maintained reference |
|---|---|
| Install and first example | [English](../README.md), [日本語](../README_ja.md), [中文](../README_zh.md) |
| Browser-first beginner workflow | [Playground](../playground/README.md) with an in-page English/Japanese/Simplified Chinese switch |
| Current priorities and remaining gates | [Roadmap](../ROADMAP.md) |
| Headless file processing: VBA implementation phases and xlflow comparison protocol | [VBA strengthening plan](headless-vba-plan.md) (planned, not current API coverage) |
| Roadmap dependency classification | [Dependency audit](roadmap-dependency-audit-2026-09-10.md) |
| Japanese, Chinese, Korean workbooks | [CJK](cjk.md) |
| European languages (locale tags, decimal-comma CSV, code pages) | [European](european.md) |
| Will my VBA macro run? | [VBA at a glance](../FUNCTIONS.md#vba-at-a-glance) |
| VBA and formula coverage | [FUNCTIONS](../FUNCTIONS.md) |
| Formula argument/mode contracts | [formula-contracts.json](../compat/formula-contracts.json); validate with `python3 -B scripts/check-formula-dispatch.py --check-docs --check-contracts` |
| Python signatures | [elixcee.pyi](../elixcee.pyi) |
| CLI commands and JSON schema | [Agent contract](agent-contract.md) |
| CI VBA diagnosis | [CI VBA diagnostics](ci-vba-diagnostics.md) |
| Support guarantees and non-goals | [v1 support contract](v1-support-contract.md) |
| Migration examples and boundaries | [Migration guide](migration.md) |
| Resource ceilings and sizing evidence | [Limits](limits.md) |
| Input/output threat model | [Security](xlsx-security-model.md) |
| Reader/VM/writer and JS boundaries | [Architecture](xlsx-architecture.md) |
| OOXML feature status matrix | [Feature matrix](../compat/ooxml-feature-matrix.json) |
| JS runtime / types / known differences | [Package](../packages/xlsx/README.md), [types](typescript-compatibility.md), [differences](compatibility-known-defects.md) |
| JS compatibility target | [Compatibility goal](xlsx-compatibility-goal.md) |
| Dependency licensing | [Licensing](licensing.md), [notices](../THIRD_PARTY_NOTICES.md) |
| Changes by release | [1.x / Unreleased](../CHANGELOG.md), [0.x archive](history/CHANGELOG-0.x.md) |

## Evidence, not current API specifications

- [Workbook benchmarks](benchmarks/README.md): fixed-library comparisons and
  incremental speedups, including withdrawn comparisons and unmet targets.
  [ElixCee 1.2.2 on Apple M4](benchmarks/release-1.2.2-2026-12-21.md) covers
  Rust and Python XLSX, VBA, and Parquet. The [December 9 comparison](benchmarks/fastest-2026-12-09.md)
  also covers Java, .NET, and JavaScript libraries. Performance changes that are
  not released yet are in [1.2.2 → `main`](measurements/unreleased-1.2.2-to-main-2026-12-22.md).
- [Reader/VM measurements](measurements/README.md): dated calibration, raw samples,
  platform limits, and unfinished validation.
- [Compatibility harnesses](../compat/README.md): oracle, differential, and fixture tests.

Results apply only to their recorded source/binary, input, host, and timing policy.
Do not replace a historical result with a current-sounding claim or multiply
speedup ratios across different baselines.

The current Chart evidence is deliberately split: bounded creation and editing
are BUILD-stage capabilities, while the macOS Excel reopen gate has only passed
for a line-chart-only smoke case; the multi-chart/bar case still repairs.

## Maintenance rules

Keep commands/schema in the agent contract, coverage in FUNCTIONS, limits in limits,
and open work in the roadmap. Link to those pages instead of copying their full text.
Date measurements and distinguish implemented, locally tested, measured, and published.

Versioned designs and exact-name compatibility pointers are retained when source,
tests, or evidence still reference them. Local ignored internal_docs notes are not
required to understand the public contract and may be absent from a fresh clone.
