# Excel for Mac oracle, first valid run — 2026-11-28

Runner: [`compat/oracle-excel-mac`](../../compat/oracle-excel-mac/README.md).
Host: Excel for Mac 16.108 (build 412), macOS 27.0.1, `ja_JP`, Python 3.13.6.
Raw results:
[formula](../../compat/oracle-excel-mac/results/formula-baseline-2026-11-28.json)
(elixcee 6ccaeac),
[reopen](../../compat/oracle-excel-mac/results/reopen-2026-11-28.json)
(elixcee e597ee3). Both builds were clean checkouts.

## Formula: 30 MATCH, 0 MISMATCH, 17 not comparable

The 47 probes from the [2026-09-11 Excel observations](formula-excel-oracle-2026-09-11.md)
were evaluated by Excel and by elixcee in the same cells.

- 30 probes match, within a relative tolerance of 1e-9.
- 17 are `ORACLE_FAILURE`. Each one calls `MAXIFS`, `MINIFS`, `XMATCH`,
  `TEXTJOIN` or `SEQUENCE`, which Excel's AppleScript `formula` setter does
  not register, so Excel answers `#NAME?`. Two of them hide the error
  (`COUNT(CHOOSE(SEQUENCE(2),1,1/0))` counts it as 0) and are excluded by
  dependency. These probes need another entry path, such as an XLSX that
  Excel recalculates on open.
- One mismatch from an earlier run was a real elixcee bug, now fixed:
  `DATE(1900,2,29)` returned 61 instead of Excel's 60, and `DAY(60)` and
  `MONTH(60)` did not report the fictitious 1900-02-29.

## Reopen: 10 of 10 CLEAN_REOPEN

Each case copies an Excel-authored fixture, edits it with elixcee, passes
`mechanical_check.py`, opens it in Excel, checks that no repair prompt
appears, and reads the edited cells back.

| Case | Edit |
|---|---|
| fixture1–4, 6, 7 | cell values and formulas on value/style/merge, VBA, table/validation, hyperlink/comment/name, internal-hyperlink and freeze-pane fixtures |
| fixture5_chart_image_edit | a cell edit on the chart/image fixture |
| fixture5_add_line_chart, _add_bar_chart, _add_line_and_bar_charts | `add_chart` into the existing Drawing |

The chart creation cases passed only after three elixcee fixes from this
run. The sheet lost its `<drawing r:id>`, so Excel showed no charts at all.
Number caches had empty `<c:v/>` points, which made Excel offer to repair
the file. And the chart pointed at another chart's style parts. With these
results, `charts` and `drawings` have `excel_reopen: supported` in
[`ooxml-feature-matrix.json`](../../compat/ooxml-feature-matrix.json).

## Not covered

- Area and pie chart creation.
- Charts in a new Drawing.
- Shape and anchor edits.
- Pivot tables and external links, which have no Excel-authored fixture.
- VBA execution (P1-D).
- Excel for Windows.
