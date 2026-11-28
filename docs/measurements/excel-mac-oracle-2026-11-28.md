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

## Rerun on 9e068d6: XLSX-file entry and authoring reopen cases

Raw results:
[formula](../../compat/oracle-excel-mac/results/formula-baseline-2026-11-28b.json),
[reopen](../../compat/oracle-excel-mac/results/reopen-2026-11-28b.json),
same host, clean checkout of elixcee 9e068d6.

**Reopen: 15 of 15 CLEAN_REOPEN.** The 10 cases above, plus five that use
the authoring APIs on Excel-authored fixtures:

| Case | Edit |
|---|---|
| fixture1_layout_create | `set_freeze_panes`, `set_row_height`, `set_column_width` |
| fixture1_hyperlink_create | `set_hyperlink` to a URL (with tooltip) and to a sheet location, on a sheet with no hyperlinks |
| fixture4_hyperlink_add | `set_hyperlink` next to existing hyperlinks |
| fixture1_comment_create | `set_comment` on a sheet with no comments (new comments and VML parts) |
| fixture4_comment_add | `set_comment` next to existing comments |

**Formula: 30 MATCH, still 17 not comparable.** The 17 probes were retried
through an XLSX file that Excel recalculates on open. Excel returned
`#NAME?` for `MAXIFS`, `MINIFS`, `XMATCH`, `TEXTJOIN` and `SEQUENCE` there
too, so this build (16.108, build 412) does not evaluate them at all; it is
not an AppleScript limitation alone. 14 probes report that `#NAME?`. The
other 3 (`count_sequence`, `count_choose_error`, `counta_choose_error`)
were recorded as `MISMATCH`, but each wraps `SEQUENCE` in `COUNT`/`COUNTA`,
so Excel counted its own `#NAME?`. They are not elixcee bugs, and the
runner now marks such probes `ORACLE_FAILURE` on the file path too, as it
already did on the AppleScript path. These functions need an Excel build
that has them, such as Excel for Windows (Microsoft 365).

## Chart types: 18 of 18 CLEAN_REOPEN

[Raw result](../../compat/oracle-excel-mac/results/reopen-2026-11-28c.json),
elixcee 162a6a8, same host. Three cases were added to the 15 above:
`fixture5_add_area_chart`, `fixture5_add_pie_chart`, and
`fixture5_add_two_series_line_chart` (a created line chart plus a second
series from `add_chart_series`). All 18 reopen without a repair prompt.

## Not covered

- Charts on a sheet with no Drawing (`add_chart` needs an existing Drawing part).
- Shape and anchor edits.
- Pivot tables and external links, which have no Excel-authored fixture.
- VBA execution (P1-D).
- Excel for Windows, and the dynamic-array functions this Excel build lacks.
