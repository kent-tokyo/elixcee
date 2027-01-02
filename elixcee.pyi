"""
Type stubs for elixcee — Excel VBA emulator (Rust / PyO3).

Row and column numbers are always 1-based (VBA / Excel convention).
"""

from __future__ import annotations

import datetime
import os
from collections.abc import Sequence
from typing import Any, Literal, Optional, TypedDict

class TableColumnInfo(TypedDict):
    id: str | None
    name: str
    totals_row_function: str | None
    totals_row_label: str | None
    calculated_column_formula: str | None

class TableInfo(TypedDict):
    name: str
    display_name: str
    ref: str
    header_row_count: int
    totals_row_count: int
    totals_row_shown: bool
    style_name: str | None
    auto_filter_ref: str | None
    autofilter_columns: list[dict[str, Any]]
    columns: list[TableColumnInfo]

class DataValidationInfo(TypedDict):
    validation_type: str
    operator: str | None
    formula1: str | None
    formula2: str | None
    allow_blank: bool
    prompt_title: str | None
    prompt: str | None
    error_style: str | None
    error_title: str | None
    error: str | None
    sqref: list[str]

def open_stream(
    path: str,
    sheet: str | None = None,
    include_row_numbers: bool = False,
    max_rows: int | None = None,
    max_row_bytes: int | None = None,
    max_columns: int | None = None,
    timeout_ms: int | None = None,
    cancellation: ReadCancellation | None = None,
) -> StreamReader: ...
class ValidationFinding(TypedDict):
    severity: str
    part: str
    code: str
    message: str

def validate(path: str) -> list[ValidationFinding]:
    """Check an .xlsx/.xlsm package for the structural problems that make Excel
    offer to repair it. An empty list means none were found. Raises ValueError
    for a non-ZIP file and OSError if it cannot be read. See docs/validate.md."""
    ...

class RepairAction(TypedDict):
    part: str
    code: str
    message: str

class RepairResult(TypedDict):
    output: str
    ok: bool
    errors_before: int | None
    errors: int
    actions: list[RepairAction]
    remaining: list[ValidationFinding]

def repair(path: str, output: str | None = None, overwrite: bool = False) -> RepairResult:
    """Repair a damaged .xlsx/.xlsm (broken ZIP, malformed XML, dangling
    relationships, content types, sheet/row/cell problems) into a new file,
    by default <name>.repaired.<ext>; the input is never changed. `ok` means
    the result has no validate() errors. Raises ValueError when nothing could
    be recovered and OSError on I/O errors. See docs/repair.md."""
    ...

def create_stream(
    path: str,
    max_pending_bytes: int | None = None,
    max_rows: int | None = None,
    max_columns: int | None = None,
    *,
    sheet_name: str | None = None,
    column_widths: Sequence[float | None] | None = None,
    number_formats: Sequence[str | None] | None = None,
    header_bold: bool = False,
    freeze_header: bool = False,
    autofilter: bool = False,
) -> StreamWriter:
    """Append-only XLSX writer. Formatting is fixed when the writer is created:
    `sheet_name` (default "Sheet1", any language, at most 31 characters),
    `column_widths` and `number_formats` for columns A, B, C, ... in order
    (None keeps a column's default; widths are in characters, 0 to 255;
    formats such as "0.0000" keep cells numeric), and the first appended
    row's style: `header_bold`, `freeze_header` (freeze the pane below it)
    and `autofilter` (over it and the rows under it). Invalid options raise
    ValueError before the file is touched."""
    ...

def create_stream_bounded(
    path: str,
    *,
    max_row_bytes: int = 16_777_216,
    max_work_bytes: int = 1_073_741_824,
    max_rows: int = 1_048_576,
    max_columns: int = 16_384,
    sheet_name: str | None = None,
    column_widths: Sequence[float | None] | None = None,
    number_formats: Sequence[str | None] | None = None,
    header_bold: bool = False,
    freeze_header: bool = False,
    autofilter: bool = False,
) -> StreamWriter:
    """create_stream with separate per-row and cumulative work limits; the
    formatting options are the same as create_stream's."""
    ...

class ReadCancellation:
    """Cooperative cancellation handle for a workbook read."""
    @property
    def cancelled(self) -> bool: ...
    def cancel(self) -> None: ...

class StreamReader:
    """Forward-only row reader for XLSX/XLSM worksheets."""
    def __init__(
        self,
        path: str,
        sheet: str | None = None,
        include_row_numbers: bool = False,
        max_rows: int | None = None,
        max_row_bytes: int | None = None,
        max_columns: int | None = None,
        timeout_ms: int | None = None,
        cancellation: ReadCancellation | None = None,
    ) -> None: ...
    def __enter__(self) -> StreamReader: ...
    def __exit__(self, exc_type: Any, exc_value: Any, traceback: Any) -> bool: ...
    def close(self) -> None: ...
    @property
    def closed(self) -> bool: ...
    @property
    def termination_reason(self) -> str | None:
        """None while active; otherwise eof, max_rows, closed, canceled,
        timeout, read_error, or internal_error."""
        ...
    @property
    def limit_reached(self) -> bool:
        """True only when more rows existed beyond max_rows."""
        ...
    @property
    def rows_read(self) -> int: ...
    def __iter__(self) -> StreamReader: ...
    def __next__(self) -> list[Any] | tuple[int, list[Any]]: ...

class StreamWriter:
    """Append-only XLSX writer for row pipelines.

    max_pending_bytes is a cumulative accepted-value estimate, not retained RSS.
    Unreleased G1 includes per-cell overhead (also for empty strings) and rejects
    over-budget rows during iteration without committing their values/counters.
    This is not a constant-memory guarantee.
    """
    def __init__(self, path: str, max_pending_bytes: int | None = None, max_rows: int | None = None, max_columns: int | None = None) -> None: ...
    def __enter__(self) -> StreamWriter: ...
    def __exit__(self, exc_type: Any, exc_value: Any, traceback: Any) -> bool: ...
    @property
    def closed(self) -> bool: ...
    @property
    def row_count(self) -> int: ...
    @property
    def pending_bytes(self) -> int: ...
    @property
    def max_pending_bytes(self) -> int: ...
    @property
    def max_row_bytes(self) -> int | None: ...
    @property
    def max_work_bytes(self) -> int: ...
    @property
    def max_rows(self) -> int | None: ...
    @property
    def max_columns(self) -> int | None: ...
    def append(self, values: Any) -> None: ...
    def close(self) -> None: ...
    def abort(self) -> None:
        """Discard temporary output without publishing; safe after close or failure."""
        ...

class InternalError(RuntimeError):
    """An internal Rust panic contained as a normal Python exception."""

# ── ExcelError ────────────────────────────────────────────────────────────────

class ExcelError:
    """Represents an Excel cell error value (#N/A, #VALUE!, #DIV/0!, etc.).

    Returned by :meth:`Vm.get_cell` and :meth:`Vm.cells` for error cells, and
    accepted by :meth:`Vm.set_cell` to store an error value.
    """

    code: str
    """The error string, e.g. ``"#N/A"``, ``"#VALUE!"``, ``"#DIV/0!"``."""

    def __init__(self, code: str) -> None: ...

# ── Vm ────────────────────────────────────────────────────────────────────────

class Vm:
    """A virtual Excel workbook / VBA interpreter.

    All row/column coordinates are **1-based** (matching VBA's ``Cells(row, col)``).
    """

    def __init__(
        self,
        on_msgbox: str = "skip",
        timeout_ms: int | None = None,
        formula_locale: Literal["en-US", "ja-JP"] = "en-US",
    ) -> None:
        """Create a new VM.

        Parameters
        ----------
        on_msgbox:
            ``"skip"`` (default) silently ignores ``MsgBox`` calls.
            ``"error"`` raises :exc:`RuntimeError` when a ``MsgBox`` is hit.
        timeout_ms:
            Optional maximum execution time in milliseconds. Raises
            :exc:`TimeoutError` when the deadline is exceeded.
        formula_locale:
            ``"en-US"`` (default) or ``"ja-JP"``.
        """
        ...

    def set_cancellation(self, cancellation: ReadCancellation | None) -> None:
        """Attach or clear a host-owned cancellation handle for VBA batches."""
        ...

    # ── VBA execution ──────────────────────────────────────────────────────────

    def run(self, vba_code: str, macro_name: str, timeout_ms: int | None = None) -> None:
        """Parse and execute *macro_name* inside *vba_code*.

        Raises :exc:`SyntaxError` on parse failure, :exc:`TimeoutError` when
        the deadline is exceeded, or :exc:`RuntimeError` on other runtime
        errors.
        """
        ...

    def enable_trace(
        self,
        execution_id: str,
        source_hash: str,
        max_events: int = 4096,
        max_bytes: int = 262144,
    ) -> None:
        """Enable a bounded trace without recording cell values or formulas."""
        ...

    def take_trace(self) -> list[dict[str, Any]]:
        """Return and clear the redaction-safe trace from the last run."""
        ...

    def set_debug_assert_policy(self, policy: str) -> None:
        """Set ``Debug.Assert`` policy to ``"ignore"`` or ``"error"``."""
        ...

    def set_input_box_responses(self, responses: list[str]) -> None:
        """Queue answers for ``InputBox``/``Application.InputBox``, used in order.

        Unanswered, ``InputBox`` returns its ``Default`` (or ``""``) and
        ``Application.InputBox`` its ``Default`` (or ``False``)."""
        ...

    def allow_dir(self, path: str) -> None:
        """Let ``Dir`` list files under ``path`` only (disabled by default)."""
        ...

    def disallow_dir(self) -> None:
        """Disable ``Dir`` again (the default)."""
        ...

    def add_workbook(self, path: str) -> str:
        """Make another workbook available to ``Workbooks.Open`` / ``Workbooks("<file name>")``.

        Only cell values are read; nothing is written back to ``path``. Any other
        file stays blocked. Returns the workbook's name.
        """
        ...

    def workbook_cells(self, workbook: str, sheet: str) -> dict[tuple[int, int], Any]:
        """Cell values of a sheet in a workbook added with ``add_workbook``."""
        ...

    @property
    def last_termination_class(self) -> str | None:
        """Stable category for the most recent execution, or ``None`` initially.

        Values are ``"success"``, ``"runtime_error"``, ``"timeout"``,
        ``"canceled"``, ``"policy_blocked"``, ``"parse_error"``, or
        ``"io_error"``. The normal Python exception is still raised on failure.
        """
        ...

    @property
    def skipped(self) -> list[dict[str, Any]]:
        """Statements the most recent run reached but elixcee does not model.

        They had no effect. Each entry has ``code`` (``"I1002"``), ``reason``,
        ``line``/``column`` (1-based, or ``None``) and ``count``. An empty list
        means no effect was dropped.
        """
        ...

    @property
    def fail_on_unsupported(self) -> bool:
        """Fail with ``RuntimeError`` (E1013) on an unmodeled statement instead of skipping it."""
        ...

    @fail_on_unsupported.setter
    def fail_on_unsupported(self, value: bool) -> None: ...

    def run_and_save(
        self,
        vba_code: str,
        macro_name: str,
        output_path: str,
        timeout_ms: int | None = None,
        *,
        trigger_events: bool = False,
    ) -> None:
        """Execute, recalculate, and atomically save a successful batch.

        With ``trigger_events=True``, run workbook and worksheet events and
        allow ``Workbook_BeforeSave`` to cancel publication.
        Failed or canceled batches leave the destination and caller VM intact.
        """
        ...

    def run_with_events(self, vba_code: str, macro_name: str, timeout_ms: int | None = None) -> None:
        """Opt into ``Workbook_Open`` and bounded ``Worksheet_Change`` dispatch."""
        ...

    def run_event(self, vba_code: str, event_name: str, timeout_ms: int | None = None) -> bool:
        """Dispatch an explicit zero-argument event; returns ``False`` when disabled or re-entry is suppressed."""
        ...

    def run_worksheet_change(
        self, vba_code: str, target_address: str, timeout_ms: int | None = None
    ) -> bool:
        """Dispatch ``Worksheet_Change(Target)`` with an explicit A1 target range.

        The handler can read ``Target.Value``, ``Address``, ``Row``, ``Column``,
        ``Rows.Count``, ``Columns.Count``, and ``Cells.Count`` for the supported
        single-area model; ``Target.Parent.Name`` identifies its worksheet.
        """
        ...

    def set_enable_events(self, enabled: bool) -> None:
        """Enable or disable explicit headless event dispatch."""
        ...

    @property
    def enable_events(self) -> bool: ...

    # ── Cell access ────────────────────────────────────────────────────────────

    def set_cell(
        self, row: int, col: int, value: Any, trigger_events: bool = False
    ) -> None:
        """Write a value and optionally dispatch cached ``Worksheet_Change``."""
        ...

    def get_cell(self, row: int, col: int) -> Any:
        """Return the value at (``row``, ``col``).  Returns ``None`` for empty cells."""
        ...

    def audit(self) -> dict[str, Any]:
        """Report formulas that break the pattern around them.

        Nothing is changed. The result has ``findings`` (each with ``code``,
        ``severity``, ``sheet``, ``cell``, ``message``, ``suggestion``),
        ``total``, ``formulas`` and ``unparsed``.
        """
        ...

    def suggest_formula(
        self, row: int, col: int, sheet: str | None = None
    ) -> list[dict[str, Any]]:
        """Formulas that would continue the pattern around a cell, best first,
        each with ``formula``, ``confidence`` and ``from``. Nothing is written."""
        ...

    def formula_context(
        self, row: int, col: int, max_chars: int = 2000, sheet: str | None = None
    ) -> str:
        """The headers and cells around a cell as ``address:value`` lines, in
        at most ``max_chars`` characters."""
        ...

    def diff(
        self, other: Vm, before_path: str | None = None, after_path: str | None = None
    ) -> dict[str, Any]:
        """Compare this workbook (before) with *other* (after).

        The result has ``total``, ``counts`` by kind and ``changes``, each
        with ``kind``, ``sheet``, ``at``, ``before`` and ``after``. Pass a
        different object than this one; use ``fork()`` to take a snapshot.
        """
        ...

    def analyze_structural_edit(
        self,
        operation: str,
        index: int,
        amount: int = 1,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Report what ``insert_rows``, ``delete_rows``, ``insert_cols`` or
        ``delete_cols`` would do to formulas and names, without doing it.

        The result has ``safe``, ``affected``, ``names`` and ``warnings``.
        """
        ...

    def analyze_sort(
        self,
        min_row: int,
        min_col: int,
        max_row: int,
        max_col: int,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """Report formulas that sorting these rows would leave reading other
        records, without sorting. The header row is not part of the range."""
        ...

    def fork(self) -> Vm:
        """Return an independent copy for isolated batch execution."""
        ...

    def get_cell_number_format(self, row: int, col: int) -> str | None:
        """Return the active sheet's resolved number-format code for a cell.

        E.g. ``"m/d/yyyy"`` for a date-formatted cell. Returns ``None`` for a
        cell with no format, the General format, or a sheet with no
        source-file styles (e.g. one created purely via ``set_sheet()``).
        Lets a caller detect a date-formatted cell (whose value otherwise
        comes back as a raw Excel serial number, e.g. ``45366``) and convert
        it itself.
        """
        ...

    @property
    def workbook_date1904(self) -> bool:
        """Whether the loaded workbook declares Excel's 1904 date system.

        This reports the workbook metadata only; date-serial conversion remains
        the caller's responsibility until the calculation contract is extended.
        """
        ...

    def cells(self) -> dict[tuple[int, int], Any]:
        """Return all non-empty cells of the active sheet as ``{(row, col): value}``."""
        ...

    def snapshot(self, include_formulas: bool = False, include_dependencies: bool = False) -> dict[str, Any]:
        """Return a detached workbook snapshot; optionally include bounded formulas, dependencies, diagnostics, and input/output candidates."""
        ...

    @property
    def can_undo(self) -> bool: ...
    @property
    def can_redo(self) -> bool: ...
    def undo(self) -> bool:
        """Restore the most recent bounded cell/formula edit."""
        ...
    def redo(self) -> bool:
        """Restore the most recently undone cell/formula edit."""
        ...
    def begin_transaction(self) -> None:
        """Start an atomic edit transaction; nested transactions are rejected.
        undo() and redo() return False until it is committed or aborted."""
        ...
    def commit_transaction(self) -> bool:
        """Commit all edits as one undoable operation."""
        ...
    def abort_transaction(self) -> bool:
        """Discard the transaction and restore its pre-edit state."""
        ...

    # ── Formula support ────────────────────────────────────────────────────────

    def set_cell_formula(self, row: int, col: int, formula: str) -> None:
        """Store *formula* (e.g. ``"=SUM(A1:A3)"``) on a cell and evaluate it immediately."""
        ...

    def set_cell_formula_batch(
        self, formulas: dict[tuple[int, int], str]
    ) -> None:
        """Set multiple cell formulas at once.

        Parameters
        ----------
        formulas:
            Mapping of ``(row, col)`` → formula string (e.g. ``"=SUM(A1:A3)"``).
        """
        ...

    @property
    def formula_locale(self) -> Literal["en-US", "ja-JP"]:
        """The locale worksheet functions and VBA conversions currently use."""
        ...

    def set_formula_locale(self, locale: Literal["en-US", "ja-JP"]) -> None:
        """Choose the worksheet formula and VBA conversion locale. Recalculate to refresh cached values."""
        ...
    def set_excel_compat(self, enabled: bool) -> None:
        """Make macros behave like Excel where elixcee's default differs.

        A cell reads assigned text as typed input (``"1,000"`` becomes a
        number), comparison is Binary without ``Option Compare``,
        ``TypeName(1)`` is ``Integer`` and using a missing sheet raises
        error 9. Off by default.
        """
        ...
    def recalculate(self) -> None:
        """Re-evaluate all cells that have a stored formula.

        Useful after writing raw values with :meth:`set_cell` when you want
        dependent formula cells to update.
        """
        ...

    # ── Sheet management ───────────────────────────────────────────────────────

    def set_sheet(self, name: str, index: int | None = None) -> None:
        """Switch the active sheet to *name* (creates it if absent).

        *index* (0-based) places a newly-created sheet at that position among
        the existing sheets instead of appending it at the end; ignored if
        *name* already exists, and clamped rather than erroring if it's past
        the current sheet count.
        """
        ...

    def delete_sheet(self, name: str) -> None:
        """Delete the sheet named *name*. Raises ``ValueError`` if it doesn't exist."""
        ...

    def rename_sheet(self, old_name: str, new_name: str) -> None:
        """Rename a sheet.

        Renaming the active sheet is supported (it stays active under the new
        name). Renaming a sheet to itself, or to a different casing of its
        own name, succeeds.

        Parameters
        ----------
        old_name:
            The sheet's current name (case-insensitive).
        new_name:
            The new name.

        Raises ``ValueError`` if *old_name* doesn't exist, *new_name* is empty
        or whitespace-only, *new_name* (case-insensitively) already names a
        *different* existing sheet, or the sheet is protected.
        """
        ...

    def set_chart_series_formulas(
        self,
        chart_part: str,
        series_index: int,
        categories: str | None = ...,
        values: str | None = ...,
    ) -> None:
        """Queue a bounded edit to an existing chart series.

        ``chart_part`` must be an ``xl/charts/chartN.xml`` path and
        ``series_index`` is zero-based. Formulas use chart XML spelling, for
        example ``Sheet1!$A$1:$A$3``.
        """
        ...

    def add_chart(
        self,
        drawing_part: str,
        chart_type: str,
        categories: str,
        values: str,
        title: str | None = None,
        from_row: int = 1,
        from_col: int = 1,
        to_row: int = 15,
        to_col: int = 8,
    ) -> str:
        """Create a bounded chart in an existing worksheet Drawing.

        Returns the generated chart-part path. Supported types are ``line``,
        ``bar``, ``area``, and ``pie``; formulas use chart XML spelling.
        """
        ...

    def add_sheet_chart(
        self,
        chart_type: str,
        series: list[dict[str, Any]],
        cell: str = "E2",
        title: str | None = None,
        x_title: str | None = None,
        y_title: str | None = None,
        legend: str | None = "r",
        grouping: str | None = None,
        horizontal: bool = False,
        width: float = 15.0,
        height: float = 7.5,
        sheet: str | None = None,
        options: dict[str, Any] | None = None,
    ) -> None:
        """Add a chart with its top-left corner on *cell*; the sheet needs no
        existing drawing. *chart_type* is ``line``, ``bar``, ``area``, ``pie``,
        ``doughnut``, ``scatter`` or ``radar``. Each series is a dict with
        ``values`` (``"'Data'!$B$2:$B$9"``), optional ``categories`` (x values
        of a scatter chart) and optional ``title`` (text, or ``"=Data!$B$1"``).
        *grouping* is ``stacked`` or ``percentStacked``; *width* and *height*
        are in centimetres; ``legend=None`` hides the legend.

        *chart_type* may also be ``bar3d``, ``line3d``, ``area3d``, ``pie3d``,
        ``ofpie``, ``bubble`` (series take ``sizes``), ``surface`` or ``stock``.
        A series dict may set ``fill`` and ``line`` (``RRGGBB``), ``line_width``
        (EMU), ``smooth``, ``marker``, ``points`` (``[(index, color)]``),
        ``trendline``, and, to combine bar, line and area charts, ``kind`` and
        ``secondary``. *options* holds ``labels`` (of ``value``, ``category``,
        ``series_name``, ``percent``) and ``x_``/``y_`` ``min``, ``max``,
        ``number_format``, ``gridlines`` and ``hidden``."""
        ...

    def add_chart_series(
        self,
        chart_part: str,
        categories: str,
        values: str,
        title: str | None = ...,
    ) -> None:
        """Add a category/value series to a chart created by ``add_chart``."""
        ...

    def set_chart_title(self, chart_part: str, text: str) -> None:
        """Queue a bounded edit or add operation for a chart title."""
        ...

    def set_chart_legend_position(self, chart_part: str, position: str) -> None:
        """Queue a bounded legend position edit or add operation (b, tr, r, l, or t)."""
        ...

    def set_chart_style(self, chart_part: str, style: int) -> None:
        """Set an existing chart style number (1 through 48)."""
        ...

    def set_chart_axis_title(
        self, chart_part: str, axis_index: int, text: str
    ) -> None:
        """Update or add a chart axis title; axis_index is zero-based."""
        ...

    def set_chart_legend_overlay(self, chart_part: str, overlay: bool) -> None:
        """Update or add the existing chart legend's overlay flag."""
        ...

    def set_chart_data_labels_show_value(
        self, chart_part: str, show_value: bool
    ) -> None:
        """Update the first existing chart data-labels showVal flag."""
        ...

    def set_chart_data_labels_show_category(
        self, chart_part: str, show_category: bool
    ) -> None:
        """Update the first existing chart data-labels showCatName flag."""
        ...

    def set_chart_data_labels_show_series_name(
        self, chart_part: str, show_series_name: bool
    ) -> None:
        """Update the first existing chart data-labels showSerName flag."""
        ...

    def set_chart_data_labels_show_percent(
        self, chart_part: str, show_percent: bool
    ) -> None:
        """Update the first existing chart data-labels showPercent flag."""
        ...

    def set_chart_data_labels_show_leader_lines(
        self, chart_part: str, show_leader_lines: bool
    ) -> None:
        """Update the first existing chart data-labels showLeaderLines flag."""
        ...

    def set_chart_data_labels_show_bubble_size(
        self, chart_part: str, show_bubble_size: bool
    ) -> None:
        """Update the first existing chart data-labels showBubbleSize flag."""
        ...

    def set_chart_data_labels_show_legend_key(
        self, chart_part: str, show_legend_key: bool
    ) -> None:
        """Update the first existing chart data-labels showLegendKey flag."""
        ...

    def set_chart_data_labels_position(self, chart_part: str, position: str) -> None:
        """Update or add the first chart data-label position.

        Accepted values are ``bestFit``, ``b``, ``ctr``, ``inBase``,
        ``inEnd``, ``l``, ``outEnd``, ``r``, and ``t``.
        """
        ...

    def set_chart_data_labels_number_format(
        self, chart_part: str, number_format: str
    ) -> None:
        """Update or add the first chart data-label number format code."""
        ...

    def set_chart_data_labels_number_format(
        self, chart_part: str, number_format: str
    ) -> None:
        """Update or add the first chart data-label number format code."""
        ...

    def set_chart_data_labels_separator(self, chart_part: str, separator: str) -> None:
        """Update or add the first chart data-label separator value."""
        ...

    def set_chart_series_name_formula(
        self, chart_part: str, series_index: int, name_formula: str
    ) -> None:
        """Queue a bounded edit to an existing chart series name formula."""
        ...

    def set_chart_series_marker_symbol(
        self, chart_part: str, series_index: int, symbol: str
    ) -> None:
        """Queue a bounded edit to an existing chart series marker symbol."""
        ...

    def set_chart_series_marker_size(
        self, chart_part: str, series_index: int, size: int
    ) -> None:
        """Queue a bounded edit to an existing chart series marker size (2..=72)."""
        ...

    def set_chart_series_smooth(
        self, chart_part: str, series_index: int, smooth: bool
    ) -> None:
        """Queue a bounded edit to an existing chart series smooth flag."""
        ...

    def set_chart_series_invert_if_negative(
        self, chart_part: str, series_index: int, enabled: bool
    ) -> None:
        """Queue a bounded edit to an existing chart series negative-value display flag."""
        ...

    def set_chart_series_deleted(
        self, chart_part: str, series_index: int, deleted: bool
    ) -> None:
        """Queue a bounded edit to an existing chart series visibility flag."""
        ...

    def set_chart_series_cache(
        self,
        chart_part: str,
        series_index: int,
        categories: list[str] | None = ...,
        values: list[str] | None = ...,
    ) -> None:
        """Update cached category/value points without changing formulas."""
        ...

    def set_chart_series_line_color(
        self, chart_part: str, series_index: int, color: str
    ) -> None:
        """Update an existing chart series solid line color using 6-digit RGB."""
        ...

    def set_chart_series_fill_color(
        self, chart_part: str, series_index: int, color: str
    ) -> None:
        """Update an existing chart series solid fill color using 6-digit RGB."""
        ...

    def set_pivot_worksheet_source(
        self,
        cache_part: str,
        sheet: str | None = ...,
        reference: str | None = ...,
    ) -> None:
        """Queue a bounded edit to an existing worksheet-backed Pivot source.

        ``cache_part`` must be an ``xl/pivotCache/*.xml`` path and
        ``reference`` must be an A1 range such as ``A1:B100``. Cache records,
        PivotTable layout, and recalculation remain out of scope.
        """
        ...

    def set_pivot_cache_refresh_on_load(
        self, cache_part: str, enabled: bool
    ) -> None:
        """Set an existing Pivot cache refreshOnLoad flag without recalculation."""
        ...

    def set_pivot_cache_field_caption(
        self, cache_part: str, field_index: int, caption: str
    ) -> None:
        """Update one existing Pivot cache field caption without recalculation."""
        ...

    def set_drawing_anchor(
        self,
        drawing_part: str,
        anchor_index: int,
        from_row: int,
        from_col: int,
        to_row: int,
        to_col: int,
    ) -> None:
        """Queue a bounded edit to an existing two-cell drawing anchor.

        Cell coordinates are 1-based and ``anchor_index`` is zero-based.
        One-cell anchors are not supported.
        """
        ...

    def set_drawing_shape_name(
        self, drawing_part: str, anchor_index: int, name: str
    ) -> None:
        """Update an existing drawing anchor's non-visual shape name."""
        ...

    def set_drawing_shape_description(
        self, drawing_part: str, anchor_index: int, description: str
    ) -> None:
        """Update an existing drawing anchor's alternative-text description."""
        ...

    def set_drawing_shape_title(
        self, drawing_part: str, anchor_index: int, title: str
    ) -> None:
        """Add or update an existing drawing anchor's title metadata."""
        ...

    def set_drawing_shape_text(
        self, drawing_part: str, anchor_index: int, text: str
    ) -> None:
        """Update the first existing DrawingML text run in a shape."""
        ...

    def set_drawing_shape_text_run(
        self, drawing_part: str, anchor_index: int, run_index: int, text: str
    ) -> None:
        """Update an existing DrawingML text run by zero-based run index."""
        ...

    def set_drawing_shape_hidden(
        self, drawing_part: str, anchor_index: int, hidden: bool
    ) -> None:
        """Add or update an existing drawing anchor's hidden metadata flag."""
        ...

    def set_drawing_shape_rotation(
        self, drawing_part: str, anchor_index: int, degrees: int
    ) -> None:
        """Update an existing shape transform rotation from 0 through 359 degrees."""
        ...

    def set_drawing_shape_flip(
        self,
        drawing_part: str,
        anchor_index: int,
        flip_horizontal: bool | None = None,
        flip_vertical: bool | None = None,
    ) -> None:
        """Update an existing shape transform's horizontal or vertical flip state."""
        ...

    def set_drawing_shape_fill(
        self, drawing_part: str, anchor_index: int, color: str
    ) -> None:
        """Update an existing shape's solid fill with RGB or ARGB hex color."""
        ...

    def set_drawing_shape_line_color(
        self, drawing_part: str, anchor_index: int, color: str
    ) -> None:
        """Update an existing shape line's solid color with RGB or ARGB hex."""
        ...

    def set_drawing_shape_line_width(
        self, drawing_part: str, anchor_index: int, width_points: float
    ) -> None:
        """Update an existing shape line width in points (0 through 1584)."""
        ...

    def set_drawing_shape_line_dash(
        self, drawing_part: str, anchor_index: int, dash: str
    ) -> None:
        """Update an existing shape line's DrawingML preset dash."""
        ...

    def set_drawing_shape_geometry(
        self, drawing_part: str, anchor_index: int, preset: str
    ) -> None:
        """Update an existing DrawingML preset geometry."""
        ...

    def move_sheet(self, name: str, new_index: int) -> None:
        """Move a sheet to an absolute 0-based position among the workbook's sheets.

        Unlike openpyxl's ``Worksheet.move_sheet(offset)`` (a relative
        offset), *new_index* here is an absolute target position (0 =
        first), matching :meth:`set_sheet`'s own *index* convention.
        Out-of-range values are clamped to the nearest end rather than
        raising. Does not check sheet protection — real Excel's per-sheet
        protection does not gate tab reordering.

        Raises ``ValueError`` if *name* doesn't exist.
        """
        ...

    def copy_sheet(self, source_name: str, new_name: str) -> None:
        """Duplicate a sheet's cells, merges, hidden-row/col state, cell
        styles, cell number formats, whole-tab visibility state, and row
        heights/column widths into a brand-new sheet.

        Appended at the end of the workbook's sheets — unlike openpyxl's own
        ``copy_worksheet`` (which places the copy immediately after the
        source), use :meth:`move_sheet` afterward if exact placement
        matters. Does not copy sheet protection status (the copy is always
        unprotected) and does not change the active sheet.

        Raises ``ValueError`` if *source_name* doesn't exist, or *new_name*
        is empty/whitespace-only or (case-insensitively) already names an
        existing sheet.
        """
        ...

    def sheet_state(self, name: str) -> str:
        """A sheet's whole-tab visibility: ``"visible"``, ``"hidden"``, or
        ``"veryHidden"`` — matching openpyxl's own ``ws.sheet_state`` string
        vocabulary exactly, no translation needed.

        Read-only for now: there's no ``set_sheet_state`` yet, and a loaded
        file's hidden/veryHidden sheet currently reverts to visible on save
        regardless of what this reports (no writer support — no real
        fixture in this project has a hidden sheet to validate the writer
        shape against).

        Raises ``ValueError`` if *name* doesn't exist. Unlike openpyxl's own
        property (which can't fail — it just reads an attribute off an
        already-resolved ``Worksheet`` object), an unknown name is a real
        error here rather than silently returning ``"visible"``.
        """
        ...

    def sheet_id(self, name: str) -> str | None:
        """Return the source XLSX sheetId, or None for a new/ODS sheet."""
        ...

    def sheet_name_for_id(self, sheet_id: str) -> str:
        """Resolve a source XLSX sheetId to the current lowercase sheet key."""
        ...

    def defined_names(self) -> dict[str, str]:
        """Every workbook-level defined name as ``{name: raw_text}`` (e.g.
        ``{"MyRange": "Sheet1!$A$1:$A$3"}``).

        *raw_text* is the exact formula-text content, **not** resolved into
        a sheet+address — elixcee's formula engine has no cross-sheet
        reference syntax (``=Sheet2!A1``) to resolve it against.
        Sheet-scoped and workbook-scoped names are not distinguished; on a
        name collision across scopes, whichever the reader encounters last
        wins.

        Independent of VBA's own ``Range(addr).Name = "x"`` runtime names —
        this reads what the *originally-loaded source file on disk*
        declares, not the VM's in-memory named-range table. Re-read on every
        call rather than cached, but always from the path passed to
        ``load_workbook``/``Vm.load_workbook_file`` — a later
        ``save_workbook(new_path)`` does not change what this reports, so it
        will not reflect a save that dropped ``<definedNames>`` (e.g. after
        ``rename_sheet``/``move_sheet``) or was written to a different path.

        Returns ``{}`` if no workbook is loaded. Raises ``ValueError`` if a
        workbook WAS loaded but its source file is no longer readable (this
        re-reads the file on every call rather than caching).
        """
        ...

    def active_sheet(self) -> str:
        """Return the name of the currently active sheet."""
        ...

    def sheet_titles(self) -> list[str]:
        """Sheet names as the workbook shows them (original casing), in tab order."""
        ...

    def sheet_names(self) -> list[str]:
        """Lowercased lookup keys, sorted alphabetically. Use :meth:`sheet_titles`
        for display names in tab order."""
        ...

    def get_sheet(self, name: str) -> dict[tuple[int, int], Any]:
        """Return all non-empty cells in the named sheet as ``{(row, col): value}``."""
        ...

    # ── Bulk worksheet range/row access ──────────────────────────────────────────
    #
    # A Python-native API for common row/range operations — not a claim of
    # openpyxl compatibility (different return-type contract, no ``Cell``
    # objects). All methods take *sheet* as a keyword; ``None`` (the default)
    # means the active sheet, and passing an explicit sheet name never changes
    # which sheet is active.

    def get_range(self, addr: str, sheet: str | None = None) -> list[list[Any]]:
        """Read a rectangular range (e.g. ``"A1:C5"``), 1-based A1 notation.

        Returns a row-major nested list, ``None`` for empty cells — same
        per-cell typing as :meth:`get_cell`.

        Parameters
        ----------
        addr:
            A single-area A1 range, e.g. ``"A1:C5"`` or a bare cell like ``"B2"``.
        sheet:
            Sheet to read from. Defaults to the active sheet.

        Raises ``ValueError`` on a multi-area, malformed, or reversed address,
        or an unknown *sheet* name.
        """
        ...

    def get_range_formulas(
        self, addr: str, sheet: str | None = None
    ) -> list[list[str | None]]:
        """Read stored formula text; value-only and empty cells return ``None``."""
        ...

    def set_range(
        self, addr: str, values: list[list[Any]], sheet: str | None = None
    ) -> None:
        """Write a rectangular range (e.g. ``"A1:C2"``), 1-based A1 notation.

        *values* must be a strictly rectangular (non-ragged) nested sequence
        whose shape exactly matches *addr*'s row×col shape. ``None`` means an
        empty cell. A ``datetime``/``date``/``time``/``timedelta`` (pandas
        and numpy ones too) is written as an Excel serial and its cell gets a
        date or time number format, unless it already has a date format. A string value starting with ``"="`` is stored literally,
        never promoted to a formula — use :meth:`set_cell_formula`/
        :meth:`set_cell_formula_batch` for that. Every value is converted and
        the shape is checked **before** any cell is touched: a validation
        failure leaves every existing cell unchanged.

        Writing into a non-anchor cell of a merged range, or into a protected
        sheet, is **not** blocked — this matches :meth:`set_cell`'s existing
        behavior.

        Parameters
        ----------
        addr:
            A single-area A1 range, e.g. ``"A1:C2"``.
        values:
            A rectangular nested sequence matching *addr*'s shape.
        sheet:
            Sheet to write to. Defaults to the active sheet.

        Raises ``ValueError`` on a bad address, ragged/mismatched shape, or an
        unknown *sheet* name; ``TypeError`` on an unsupported value type.
        """
        ...

    def append_row(self, values: list[Any], sheet: str | None = None) -> int:
        """Write one row just past the sheet's used range.

        Uses the true max used row (row 1 if the sheet is empty/all-empty),
        so this is correct on a sparse sheet. Returns the 1-based row number
        written. Same validate-then-commit and active-sheet-preservation
        guarantees as :meth:`set_range`.

        Raises ``ValueError`` if *values* is empty or *sheet* is unknown;
        ``TypeError`` on an unsupported value type.
        """
        ...

    def iter_rows(
        self,
        min_row: int = 1,
        max_row: int | None = None,
        min_col: int = 1,
        max_col: int | None = None,
        sheet: str | None = None,
    ) -> list[list[Any]]:
        """Values-only iteration over a rectangular region, 1-based bounds.

        *max_row*/*max_col* default to the sheet's used range. On a sheet
        with no non-empty cells at all **and** no explicit *max_row*, returns
        ``[]`` rather than one row of ``None``\\ s.

        Returns plain nested lists — this does **not** claim openpyxl
        ``Cell``-object compatibility (no ``.value``/``.style``/etc attached,
        just the values).
        """
        ...

    def iter_cols(
        self,
        min_row: int = 1,
        max_row: int | None = None,
        min_col: int = 1,
        max_col: int | None = None,
        sheet: str | None = None,
    ) -> list[list[Any]]:
        """Values-only, column-major iteration over a rectangular region —
        the transposed sibling of :meth:`iter_rows`. Each returned inner
        list is one column's values, top to bottom.

        *max_row*/*max_col* default to the sheet's used range. On a sheet
        with no non-empty cells at all **and** no explicit *max_col*, returns
        ``[]`` rather than one column of ``None``\\ s.

        Returns plain nested lists — this does **not** claim openpyxl
        ``Cell``-object compatibility (no ``.value``/``.style``/etc attached,
        just the values).
        """
        ...

    def max_row(self, sheet: str | None = None) -> int | None:
        """Highest used row number, or ``None`` for a sheet with zero
        non-empty cells (never ``0``)."""
        ...

    def max_column(self, sheet: str | None = None) -> int | None:
        """Highest used column number, or ``None`` for a sheet with zero
        non-empty cells (never ``0``)."""
        ...

    def calculate_dimension(self, sheet: str | None = None) -> str | None:
        """The used range as an A1-style string (e.g. ``"B2:D10"``), or
        ``None`` for a sheet with zero non-empty cells (never ``"A1:A1"``).

        Min-anchored, not A1-anchored: if the only populated cell is ``C3``,
        this returns ``"C3:C3"``, not ``"A1:C3"``.
        """
        ...

    def insert_rows(
        self, idx: int, amount: int = 1, sheet: str | None = None
    ) -> None:
        """Insert *amount* blank rows before 1-based row *idx*, shifting *idx*
        and everything below it down. Mirrors openpyxl's
        ``Worksheet.insert_rows(idx, amount=1)``.

        Shifts formula references workbook-wide, defined names, merged
        ranges, tables, data validation, conditional formats, filters,
        hidden-row markers, cell styles/number formats and row heights.
        Anything reaching the last row (1,048,576) is clamped there, as in
        Excel.

        Parameters
        ----------
        idx:
            1-based row number to insert before.
        amount:
            Number of rows to insert.
        sheet:
            Sheet to modify. Defaults to the active sheet; never changes
            which sheet is active.

        Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs
        past row 1,048,576, an insert would push non-empty cells (values,
        formulas, cell formats, comments, hyperlinks, merges or tables) off
        the end of the sheet, the sheet is protected, or *sheet* is unknown.
        Nothing is changed when it raises.
        """
        ...

    def delete_rows(
        self, idx: int, amount: int = 1, sheet: str | None = None
    ) -> None:
        """Delete *amount* rows starting at 1-based row *idx*, shifting
        everything below the deleted band up. Mirrors openpyxl's
        ``Worksheet.delete_rows(idx, amount=1)``.

        Same shifting rules as :meth:`insert_rows`.

        Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs
        past row 1,048,576, an insert would push non-empty cells (values,
        formulas, cell formats, comments, hyperlinks, merges or tables) off
        the end of the sheet, the sheet is protected, or *sheet* is unknown.
        Nothing is changed when it raises.
        """
        ...

    def insert_cols(
        self, idx: int, amount: int = 1, sheet: str | None = None
    ) -> None:
        """Insert *amount* blank columns before 1-based column *idx*,
        shifting *idx* and everything to its right, right. Mirrors
        openpyxl's ``Worksheet.insert_cols(idx, amount=1)``.

        Same shifting rules as :meth:`insert_rows`.

        Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs
        past column 16,384 (``XFD``), an insert would push non-empty cells
        off the end of the sheet, the sheet is protected, or *sheet* is
        unknown. Nothing is changed when it raises.
        """
        ...

    def delete_cols(
        self, idx: int, amount: int = 1, sheet: str | None = None
    ) -> None:
        """Delete *amount* columns starting at 1-based column *idx*,
        shifting everything to the right of the deleted band left. Mirrors
        openpyxl's ``Worksheet.delete_cols(idx, amount=1)``.

        Same shifting rules as :meth:`insert_rows`.

        Raises ``ValueError`` if *idx*/*amount* is 0, the edited band runs
        past column 16,384 (``XFD``), an insert would push non-empty cells
        off the end of the sheet, the sheet is protected, or *sheet* is
        unknown. Nothing is changed when it raises.
        """
        ...

    def merged_cells(self, sheet: str | None = None) -> list[str]:
        """Return every merged range on a sheet as A1-style strings (e.g.
        ``["B1:C1"]``).

        Order matches source-file/insertion order (never re-sorted) — do not
        assume alphabetical or row-major order.

        Raises ``ValueError`` if *sheet* is unknown.
        """
        ...

    def tables(self, sheet: str | None = None) -> list[TableInfo]:
        """Return a detached typed projection of the sheet's table metadata.

        The projection is structural: calculated-column formulas remain raw text
        and are not evaluated, while unknown OOXML attributes remain preserved by
        the round-trip writer.
        """
        ...

    def data_validations(self, sheet: str | None = None) -> list[DataValidationInfo]:
        """Return a detached typed projection of worksheet validation rules.

        This reports rule metadata and ranges; it does not validate existing cell
        values or execute validation formulas.
        """
        ...

    def merge_cells(self, addr: str, sheet: str | None = None) -> None:
        """Creates a merge over *addr*.

        Rejects a single-cell address (nothing would actually be merged) and
        rejects a merge that would overlap an existing one on the same
        sheet. Does **not** touch cell values — whatever is in the covered
        cells (if anything) stays exactly as it was.

        Raises ``ValueError`` on a bad, oversized, or single-cell address, an
        overlapping merge, or an unknown *sheet* name.
        """
        ...

    def unmerge_cells(self, addr: str, sheet: str | None = None) -> None:
        """Removes a merge whose range exactly matches *addr*.

        An inexact/partial match is rejected rather than silently no-opping.

        Raises ``ValueError`` on a bad or oversized address, no exact match,
        or an unknown *sheet* name.
        """
        ...

    def move_range(
        self,
        addr: str,
        rows: int = 0,
        cols: int = 0,
        sheet: str | None = None,
    ) -> None:
        """Moves the range at *addr* by *rows* rows and *cols* columns
        (either may be negative, moving up/left) — same-sheet only.

        A reference (unqualified, or qualified naming this sheet) whose
        target cell falls inside *addr* follows the move to its new
        location, regardless of whether the referencing formula's own cell
        is inside or outside the moved range — matches real Excel's own
        "reference tracks cell identity" behavior, not a relative-offset
        rule. A range reference (e.g. inside a ``SUM``) with exactly one
        corner inside the moved area has unconfirmed behavior in real
        Excel; rather than guess, the **whole** move is rejected and
        nothing changes.

        Source and destination may overlap — handled atomically. A
        pre-existing cell at the destination that isn't itself part of the
        move is overwritten, matching real Excel's own paste behavior.

        Does **not** move merges, styles, number formats, hidden rows/
        columns, row heights, or column widths. Cached values are left
        stale — call :meth:`recalculate` yourself if you need fresh
        values. Cross-sheet moves are not supported.

        Raises ``ValueError`` on a bad/oversized address, a destination
        that would fall outside the sheet, an unknown *sheet*, or the
        ambiguous range-reference case above.
        """
        ...

    def hidden_rows(self, sheet: str | None = None) -> list[int]:
        """Every hidden row number on a sheet, as a sorted list of 1-based
        row numbers (e.g. ``[5, 6, 9]``). Expanded, not interval-form.

        Raises ``ValueError`` if *sheet* is unknown.
        """
        ...

    def hidden_columns(self, sheet: str | None = None) -> list[int]:
        """Column-axis mirror of :meth:`hidden_rows`."""
        ...

    def set_row_hidden(
        self, row: int, hidden: bool = True, sheet: str | None = None
    ) -> None:
        """Hides or unhides a single row (1-based).

        Hiding an already-hidden row is a no-op; unhiding an already-visible
        row is a no-op.

        Raises ``ValueError`` if *row* is 0 or exceeds Excel's own grid limit
        (1,048,576 rows), or *sheet* is unknown.
        """
        ...

    def set_column_hidden(
        self, col: int, hidden: bool = True, sheet: str | None = None
    ) -> None:
        """Column-axis mirror of :meth:`set_row_hidden`.

        Raises ``ValueError`` if *col* is 0 or exceeds Excel's own grid limit
        (16,384 columns), or *sheet* is unknown.
        """
        ...

    def row_height(self, row: int, sheet: str | None = None) -> float | None:
        """A row's explicit height in points, or ``None`` if it was never
        explicitly set (it uses the sheet's default row height). Set it with
        :meth:`set_row_height`.

        Raises ``ValueError`` if *sheet* is unknown.
        """
        ...

    def column_width(self, col: int, sheet: str | None = None) -> float | None:
        """A column's explicit width in characters (the XLSX unit), or
        ``None`` if never explicitly set. Set it with :meth:`set_column_width`.

        Raises ``ValueError`` if *sheet* is unknown.
        """
        ...

    def set_row_height(self, row: int, height: float | None, sheet: str | None = None) -> None:
        """Set 1-based *row*'s height in points (openpyxl's
        ``row_dimensions[row].height``); ``None`` restores the default.

        Raises ``ValueError`` if *row* is outside 1..=1,048,576, *height* is
        outside 0..=409, or *sheet* is unknown.
        """
        ...

    def set_column_width(self, col: int | str, width: float | None, sheet: str | None = None) -> None:
        """Set a column's width in characters (openpyxl's
        ``column_dimensions["B"].width``); ``None`` restores the default.
        *col* is a 1-based number, a letter (``"B"``), or a letter range
        (``"B:D"``).

        Raises ``ValueError`` on a bad column, a *width* outside 0..=255, or an
        unknown *sheet*.
        """
        ...

    def set_freeze_panes(self, cell: str | None, sheet: str | None = None) -> None:
        """Freeze the rows above and columns left of *cell* (openpyxl's
        ``ws.freeze_panes = "B2"``). ``"A2"`` freezes row 1, ``"B1"`` column A;
        ``None`` or ``"A1"`` unfreezes. Other view settings are kept.

        Raises ``ValueError`` if *cell* is not a single cell or *sheet* is unknown.
        """
        ...

    def set_hyperlink(
        self,
        cell: str,
        url: str | None = None,
        location: str | None = None,
        tooltip: str | None = None,
        display: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Add a hyperlink to *cell* (openpyxl's ``cell.hyperlink``), replacing
        any link covering it. Give exactly one of *url* (external address,
        e.g. ``"https://..."`` or ``"mailto:..."``) or *location* (inside the
        workbook, e.g. ``"Sheet2!A1"``). The cell value is not changed.

        Raises ``ValueError`` on a non-single-cell address, both/neither of
        *url* and *location*, or an unknown *sheet*.
        """
        ...

    def remove_hyperlink(self, cell: str, sheet: str | None = None) -> None:
        """Remove any hyperlink covering *cell* on the next save."""
        ...

    def set_comment(
        self, cell: str, text: str, author: str | None = None, sheet: str | None = None
    ) -> None:
        """Add or replace the note (openpyxl's ``cell.comment``) on *cell*.
        Other notes on the sheet are kept unchanged on save."""
        ...

    def remove_comment(self, cell: str, sheet: str | None = None) -> None:
        """Remove the note on *cell* on the next save, if there is one."""
        ...

    def get_comment(self, cell: str, sheet: str | None = None) -> dict[str, str] | None:
        """The note on *cell* as ``{"text", "author"}``, including unsaved edits."""
        ...
    def set_rich_text(
        self, cell: str, runs: str | list[str | dict[str, Any]], sheet: str | None = None
    ) -> None:
        """Write rich text (runs with their own fonts) into *cell*; the value
        becomes the joined text. Run dicts take ``"text"`` and ``"bold"``,
        ``"italic"``, ``"strike"``, ``"underline"``, ``"color"``,
        ``"theme_color"``, ``"size"``, ``"font"``, ``"vert_align"``,
        ``"family"``, ``"charset"``, ``"scheme"``."""
        ...
    def get_rich_text(
        self, cell: str, sheet: str | None = None, loaded: bool = True
    ) -> list[dict[str, Any]] | None:
        """The rich-text runs of *cell*, or ``None`` for plain text."""
        ...

    def add_conditional_format(
        self,
        sqref: str,
        kind: str,
        operator: str | None = None,
        formula: str | None = None,
        formula2: str | None = None,
        text: str | None = None,
        rank: int = 10,
        percent: bool = False,
        bottom: bool = False,
        above: bool = True,
        colors: list[str] | None = None,
        color: str | None = None,
        font_color: str | None = None,
        fill_color: str | None = None,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        stop_if_true: bool = False,
        sheet: str | None = None,
    ) -> None:
        """Add a conditional-format rule. *kind* is ``"cellIs"``, ``"expression"``,
        ``"containsText"``, ``"notContainsText"``, ``"beginsWith"``, ``"endsWith"``,
        ``"duplicateValues"``, ``"uniqueValues"``, ``"top10"``, ``"aboveAverage"``,
        ``"colorScale"`` or ``"dataBar"``. Existing rules are kept unchanged."""
        ...

    def add_image(
        self,
        image: str | os.PathLike[str] | bytes | bytearray,
        cell: str = "A1",
        width: int | None = None,
        height: int | None = None,
        description: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Insert a PNG, JPEG or GIF (path or bytes) with its top-left corner on
        *cell*. *width*/*height* are pixels; giving one keeps the aspect ratio.
        The sheet's existing charts and pictures are kept."""
        ...

    def clear_conditional_formats(self, sheet: str | None = None) -> None:
        """Remove every conditional-format rule on the sheet on the next save."""
        ...

    def comments(self, sheet: str | None = None) -> list[dict[str, str]]:
        """Every note on the sheet, sorted by position, as dicts with
        ``cell``, ``text`` and ``author``."""
        ...

    def freeze_panes(self, sheet: str | None = None) -> str | None:
        """The first scrollable cell of the frozen panes (e.g. ``"B2"``), or
        ``None``. Reflects :meth:`set_freeze_panes`, else the loaded file."""
        ...

    def set_page_setup(
        self,
        *,
        orientation: str | None = None,
        paper_size: int | None = None,
        scale: int | None = None,
        fit_to_width: int | None = None,
        fit_to_height: int | None = None,
        first_page_number: int | None = None,
        page_order: str | None = None,
        black_and_white: bool | None = None,
        draft: bool | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set page-setup options (openpyxl's ``ws.page_setup``). ``None`` keeps
        a value. *orientation* is ``"portrait"``/``"landscape"``; *paper_size*
        is Excel's number (9 = A4, 1 = Letter); *scale* (10-400 %) turns
        fit-to-page off; *fit_to_width*/*fit_to_height* (pages, 0 = automatic)
        turn it on; *page_order* is ``"downThenOver"``/``"overThenDown"``.
        Raises ``ValueError`` on an invalid value or unknown *sheet*."""
        ...

    def set_page_margins(
        self,
        *,
        left: float | None = None,
        right: float | None = None,
        top: float | None = None,
        bottom: float | None = None,
        header: float | None = None,
        footer: float | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set page margins in inches (openpyxl's ``ws.page_margins``)."""
        ...

    def set_print_options(
        self,
        *,
        grid_lines: bool | None = None,
        headings: bool | None = None,
        horizontal_centered: bool | None = None,
        vertical_centered: bool | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set print options (openpyxl's ``ws.print_options``)."""
        ...

    def set_header_footer(
        self,
        *,
        left_header: str | None = None,
        center_header: str | None = None,
        right_header: str | None = None,
        left_footer: str | None = None,
        center_footer: str | None = None,
        right_footer: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set header/footer sections (openpyxl's ``ws.oddHeader.left.text``),
        Excel codes included (``"&P / &N"``). ``""`` clears, ``None`` keeps."""
        ...

    def set_print_area(self, area: str | None, sheet: str | None = None) -> None:
        """Set the print area (``"A1:F40"``, ``"A1:B5,D1:E5"``); ``None`` removes it."""
        ...

    def set_print_titles(
        self, rows: str | None = None, cols: str | None = None, sheet: str | None = None
    ) -> None:
        """Set rows (``"1:2"``) / columns (``"A:B"``) printed on every page.
        ``""`` removes, ``None`` keeps."""
        ...

    def page_setup(self, sheet: str | None = None) -> dict[str, Any]:
        """The page setup set in this session (or by a macro), else Excel's
        defaults: orientation, paper_size, fit_to_page, scale, fit_to_width,
        fit_to_height, first_page_number, page_order, black_and_white, draft,
        margin_left/right/top/bottom/header/footer (inches), grid_lines,
        headings, horizontal_centered, vertical_centered, left/center/right
        _header/_footer, print_area, print_title_rows, print_title_cols."""
        ...

    def set_tab_color(self, color: str | None, sheet: str | None = None) -> None:
        """Set the sheet tab colour as ``"RRGGBB"``/``"AARRGGBB"``; ``None`` removes it."""
        ...

    def tab_color(self, sheet: str | None = None) -> str | None:
        """The tab colour as ``"AARRGGBB"`` (set here, else the loaded file's), or ``None``."""
        ...

    def set_sheet_state(self, name: str, state: str) -> None:
        """Show or hide a sheet: ``"visible"``, ``"hidden"`` or ``"veryHidden"``.
        Raises ``ValueError`` when hiding the active or last visible sheet."""
        ...

    def set_defined_name(self, name: str, refers_to: str, sheet: str | None = None) -> None:
        """Add or replace a defined name (``"Sheet1!$A$1:$B$5"``, ``"0.08"``);
        with *sheet*, local to that sheet."""
        ...

    def remove_defined_name(self, name: str, sheet: str | None = None) -> bool:
        """Remove a defined name; ``False`` when there was none."""
        ...

    def protect_sheet(
        self,
        password: str | None = None,
        *,
        allow: list[str] | None = None,
        password_hash: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Protect the sheet in the saved file (openpyxl's ``ws.protection``).
        *allow* lists permitted actions (``"select_locked_cells"``,
        ``"select_unlocked_cells"``, ``"format_cells"``, ``"format_columns"``,
        ``"format_rows"``, ``"insert_columns"``, ``"insert_rows"``,
        ``"insert_hyperlinks"``, ``"delete_columns"``, ``"delete_rows"``,
        ``"sort"``, ``"auto_filter"``, ``"pivot_tables"``, ``"edit_objects"``,
        ``"edit_scenarios"``); default: selecting cells only. *password* is
        stored as Excel's legacy hash (not strong security)."""
        ...

    def unprotect_sheet(self, sheet: str | None = None) -> None:
        """Remove the sheet's protection (also a loaded file's) in the saved file."""
        ...

    def sheet_protection(self, sheet: str | None = None) -> dict[str, Any] | None:
        """``{"password_hash": ..., "allow": [...]}`` or ``None`` when unprotected."""
        ...

    def protect_workbook(
        self,
        password: str | None = None,
        *,
        structure: bool = True,
        windows: bool = False,
        password_hash: str | None = None,
    ) -> None:
        """Protect the workbook structure / windows in the saved file (``wb.security``)."""
        ...

    def unprotect_workbook(self) -> None:
        """Remove the workbook protection in the saved file."""
        ...

    def workbook_protection(self) -> dict[str, Any] | None:
        """``{"password_hash": ..., "structure": bool, "windows": bool}`` or ``None``."""
        ...

    def group_rows(
        self,
        start: int,
        end: int | None = None,
        outline_level: int = 1,
        hidden: bool = False,
        sheet: str | None = None,
    ) -> None:
        """Group rows *start*..*end* at *outline_level* (1-7, 0 ungroups);
        *hidden* collapses the group (openpyxl's ``row_dimensions.group``)."""
        ...

    def group_columns(
        self,
        start: int | str,
        end: int | str | None = None,
        outline_level: int = 1,
        hidden: bool = False,
        sheet: str | None = None,
    ) -> None:
        """Group columns (ints, letters, or a ``"B:D"`` span)."""
        ...

    def ungroup_rows(self, start: int, end: int | None = None, sheet: str | None = None) -> None:
        """Remove rows from the outline and show them."""
        ...

    def ungroup_columns(
        self, start: int | str, end: int | str | None = None, sheet: str | None = None
    ) -> None:
        """Remove columns from the outline and show them."""
        ...

    def row_outline_level(self, row: int, sheet: str | None = None) -> int:
        """The row's outline level (0-7), including a loaded file's."""
        ...

    def column_outline_level(self, col: int | str, sheet: str | None = None) -> int:
        """The column's outline level (0-7), including a loaded file's."""
        ...

    def set_properties(
        self,
        *,
        title: str | None = None,
        subject: str | None = None,
        creator: str | None = None,
        keywords: str | None = None,
        description: str | None = None,
        last_modified_by: str | None = None,
        revision: str | None = None,
        category: str | None = None,
        content_status: str | None = None,
        identifier: str | None = None,
        language: str | None = None,
        version: str | None = None,
        created: "datetime.datetime | datetime.date | str | None" = None,
        modified: "datetime.datetime | datetime.date | str | None" = None,
        last_printed: "datetime.datetime | datetime.date | str | None" = None,
    ) -> None:
        """Set document properties (``docProps/core.xml``, openpyxl's
        ``wb.properties``). ``None`` keeps, ``""`` removes. Dates: datetime
        (naive = UTC), date, or W3CDTF text. *modified* is not auto-stamped."""
        ...

    def properties(self) -> dict[str, str]:
        """The document properties the saved file will have; dates as W3CDTF text."""
        ...

    def set_sheet_view(
        self,
        *,
        zoom: int | None = None,
        show_grid_lines: bool | None = None,
        show_headers: bool | None = None,
        show_zeros: bool | None = None,
        right_to_left: bool | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set view options (openpyxl's ``ws.sheet_view``); zoom is 10-400 %."""
        ...

    def sheet_view(self, sheet: str | None = None) -> dict[str, Any]:
        """``zoom``, ``show_grid_lines``, ``show_headers``, ``show_zeros``, ``right_to_left``."""
        ...

    def add_page_break(
        self, row: int | None = None, col: int | str | None = None, sheet: str | None = None
    ) -> None:
        """Add a manual page break after *row* and/or column *col*."""
        ...

    def remove_page_break(
        self, row: int | None = None, col: int | str | None = None, sheet: str | None = None
    ) -> None:
        """Remove a manual page break after *row* and/or column *col*."""
        ...

    def page_breaks(self, sheet: str | None = None) -> dict[str, list[int]]:
        """``{"rows": [...], "cols": [...]}``: a break follows each listed row/column."""
        ...

    def sort_range(
        self,
        addr: str,
        key_col: int | None = None,
        descending: bool = False,
        header: bool = False,
        sheet: str | None = None,
        *,
        keys: list[int | tuple[int, bool]] | None = None,
        match_case: bool = False,
        left_to_right: bool = False,
    ) -> None:
        """Sort a rectangular range in place, like Excel's Sort dialog.

        Not from openpyxl (which has no sort primitive of its own).

        One key: ``sort_range("A1:C10", 2, descending=True, header=True)``
        (*key_col* is the sheet's absolute column number). Several keys,
        most significant first: ``keys=[2, (3, True)]`` — each an absolute
        column number, or a ``(column, descending)`` pair. With
        *left_to_right=True* the columns are reordered instead and each key
        is an absolute *row* number; *header=True* then keeps the first
        column in place. *match_case=True* sorts lower case before upper
        case; otherwise text compares without case.

        Order follows Excel: numbers and dates, then text, then logicals,
        then errors; blank cells always last; equal keys keep their order.
        Formulas move with their rows, relative references adjusted as in
        Excel; cell formatting stays in place.
        Does **not** check sheet protection — matches :meth:`set_range`'s
        bulk cell-value-write precedent.

        Raises ``ValueError`` on a bad or oversized address, a key outside
        *addr*, both or neither of *key_col* and *keys*, or an unknown
        *sheet* name.
        """
        ...

    # ── Styles and number formats ──────────────────────────────────────────────

    def set_number_format(self, addr: str, format_code: str, sheet: str | None = None) -> None:
        """Set every cell in *addr* (e.g. ``"B2:B100"``) to *format_code*
        (e.g. ``"#,##0.00"``). Other style attributes are preserved; cells that
        share a style with cells outside *addr* get their own style index.
        The ``styles.xml`` write is deferred to :meth:`save_workbook`.

        Raises ``ValueError`` on a bad/oversized address or an unknown *sheet*.
        """
        ...

    def set_style(
        self,
        addr: str,
        font: dict[str, Any] | None = None,
        fill: dict[str, Any] | None = None,
        border: dict[str, Any] | None = None,
        alignment: dict[str, Any] | None = None,
        protection: dict[str, Any] | None = None,
        named_style: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Merge font/fill/border/alignment/protection properties, and/or apply an
        existing named style, onto every cell in *addr*. At least one argument is
        required; keys a dict omits keep the cell's current value.

        - ``font``: ``bold``, ``italic``, ``underline``, ``strike`` (bool),
          ``size`` (number), ``color`` (hex), ``name`` (str).
        - ``fill``: ``type`` (``"solid"`` with ``color``, or ``"none"`` to remove
          the fill). Replaces the whole fill.
        - ``border``: ``left``/``right``/``top``/``bottom``/``diagonal``, each a
          dict with ``style`` (e.g. ``"thin"``) and/or ``color``.
        - ``alignment``: ``horizontal``, ``vertical`` (str), ``wrap_text``
          (bool), ``indent`` (int >= 0).
        - ``protection``: ``locked``, ``hidden`` (bool).
        - ``named_style``: a name already in the loaded file's ``<cellStyles>``;
          an unknown name surfaces as ``OSError`` from :meth:`save_workbook`.

        Colors are ``"RRGGBB"`` or ``"AARRGGBB"`` (optional ``#``); theme colors
        cannot be set. Raises ``ValueError``/``TypeError`` on malformed input.
        """
        ...

    def get_style(self, addr: str, sheet: str | None = None) -> dict[str, Any]:
        """Return one cell's effective style as nested dicts with the keys
        :meth:`set_style` accepts: ``font``, ``fill``, ``border``, ``alignment``
        and ``protection``. Theme colors read back as ``None``."""
        ...

    def set_row_style(
        self,
        row: int,
        font: dict[str, Any] | None = None,
        fill: dict[str, Any] | None = None,
        border: dict[str, Any] | None = None,
        alignment: dict[str, Any] | None = None,
        protection: dict[str, Any] | None = None,
        named_style: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set 1-based *row*'s default style (used by cells with no style of their
        own). Arguments as in :meth:`set_style`."""
        ...

    def set_column_style(
        self,
        col: int,
        font: dict[str, Any] | None = None,
        fill: dict[str, Any] | None = None,
        border: dict[str, Any] | None = None,
        alignment: dict[str, Any] | None = None,
        protection: dict[str, Any] | None = None,
        named_style: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Set 1-based *col*'s default style. Arguments as in :meth:`set_style`."""
        ...

    def copy_style(self, source: str, dest: str, sheet: str | None = None) -> None:
        """Copy single cell *source*'s complete style onto every cell in *dest*
        (Excel's Format Painter). Resolved at save time, after other style edits.

        Raises ``ValueError`` if *source* is not exactly one cell, *dest* is a
        bad address, or *sheet* is unknown.
        """
        ...

    # ── Tables ─────────────────────────────────────────────────────────────────

    def create_table(
        self,
        ref: str,
        sheet: str | None = None,
        name: str | None = None,
        display_name: str | None = None,
        style_name: str | None = None,
    ) -> None:
        """Create a table over *ref* (header row included). Header text is read
        from the sheet's first row of *ref*, which must not contain blanks. At
        least one of *name*/*display_name* is required; the other defaults to it.

        Raises ``ValueError`` on an unknown sheet, bad address, missing name,
        overlap with an existing table, or a blank header cell.
        """
        ...

    def edit_table(
        self,
        name: str,
        sheet: str | None = None,
        display_name: str | None = None,
        ref: str | None = None,
        style_name: str | None = None,
        totals_row_shown: bool | None = None,
        add_columns: list[str] | None = None,
        remove_columns: list[str] | None = None,
    ) -> None:
        """Rename, resize, restyle, show/hide totals, or add/remove columns of an
        existing table. ``None`` leaves a property unchanged. *add_columns*
        appends empty columns at the right edge; *remove_columns* deletes the
        column's cell values and shifts later columns left.

        Raises ``ValueError`` on an unknown sheet/table/column or a bad address.
        """
        ...

    # ── Data validation ────────────────────────────────────────────────────────

    def add_data_validation(
        self,
        sqref: str,
        validation_type: str,
        operator: str | None = None,
        formula1: str | None = None,
        formula2: str | None = None,
        allow_blank: bool = True,
        prompt_title: str | None = None,
        prompt: str | None = None,
        error_style: str | None = None,
        error_title: str | None = None,
        error: str | None = None,
        sheet: str | None = None,
    ) -> int:
        """Add a data-validation rule over *sqref* (space-separated A1 ranges) and
        return its index in :meth:`data_validations`.

        Raises ``ValueError`` if *sqref* is empty or malformed, or *sheet* is unknown.
        """
        ...

    def remove_data_validation(self, index: int, sheet: str | None = None) -> None:
        """Remove the data-validation rule at *index*.

        Raises ``ValueError`` if *index* is out of range or *sheet* is unknown.
        """
        ...

    # ── AutoFilter ─────────────────────────────────────────────────────────────
    #
    # ``col_offset`` is 0-based relative to the filter range's left edge (VBA's
    # ``Field`` is 1-based). Every ``set_*_filter`` call re-evaluates row
    # visibility once, from all active columns; it is not live.

    def add_autofilter(self, ref: str, sheet: str | None = None) -> None:
        """Turn on a criteria-free autofilter over *ref* (header row included),
        replacing any existing sheet autofilter."""
        ...

    def remove_autofilter(self, sheet: str | None = None) -> None:
        """Remove the sheet's autofilter and unhide rows inside its range."""
        ...

    def autofilter(self, sheet: str | None = None) -> dict[str, Any] | None:
        """The sheet's autofilter as ``{"ref": ..., "columns": [...]}``, or ``None``.
        Each column dict has a ``"type"`` of ``"values"``, ``"custom"``,
        ``"blank"``, ``"top10"``, or ``"date_group"``."""
        ...

    def set_equality_filter(self, col_offset: int, values: list[str], sheet: str | None = None) -> None:
        """Keep only rows whose display text in *col_offset* is one of *values*."""
        ...

    def set_custom_filter(
        self,
        col_offset: int,
        operator: str,
        value: str,
        and_: bool = True,
        operator2: str | None = None,
        value2: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Apply a one- or two-condition custom filter to *col_offset*."""
        ...

    def set_blank_filter(self, col_offset: int, sheet: str | None = None) -> None:
        """Keep only rows whose *col_offset* cell is blank."""
        ...

    def set_top10_filter(
        self,
        col_offset: int,
        val: float,
        top: bool = True,
        percent: bool = False,
        sheet: str | None = None,
    ) -> None:
        """Keep the top (or bottom) *val* items, or *val* percent, of *col_offset*."""
        ...

    def set_date_group_filter(
        self,
        col_offset: int,
        year: int | None = None,
        month: int | None = None,
        day: int | None = None,
        hour: int | None = None,
        minute: int | None = None,
        second: int | None = None,
        grouping: str = "day",
        sheet: str | None = None,
    ) -> None:
        """Keep rows whose date in *col_offset* falls in one date bucket."""
        ...

    def clear_filter_column(self, col_offset: int, sheet: str | None = None) -> None:
        """Remove *col_offset*'s criteria, keeping the autofilter itself."""
        ...

    def set_table_equality_filter(
        self, table_name: str, col_offset: int, values: list[str], sheet: str | None = None
    ) -> None:
        """Table-embedded version of :meth:`set_equality_filter`."""
        ...

    def set_table_custom_filter(
        self,
        table_name: str,
        col_offset: int,
        operator: str,
        value: str,
        and_: bool = True,
        operator2: str | None = None,
        value2: str | None = None,
        sheet: str | None = None,
    ) -> None:
        """Table-embedded version of :meth:`set_custom_filter`."""
        ...

    def set_table_blank_filter(self, table_name: str, col_offset: int, sheet: str | None = None) -> None:
        """Table-embedded version of :meth:`set_blank_filter`."""
        ...

    def set_table_top10_filter(
        self,
        table_name: str,
        col_offset: int,
        val: float,
        top: bool = True,
        percent: bool = False,
        sheet: str | None = None,
    ) -> None:
        """Table-embedded version of :meth:`set_top10_filter`."""
        ...

    def set_table_date_group_filter(
        self,
        table_name: str,
        col_offset: int,
        year: int | None = None,
        month: int | None = None,
        day: int | None = None,
        hour: int | None = None,
        minute: int | None = None,
        second: int | None = None,
        grouping: str = "day",
        sheet: str | None = None,
    ) -> None:
        """Table-embedded version of :meth:`set_date_group_filter`."""
        ...

    def clear_table_filter_column(self, table_name: str, col_offset: int, sheet: str | None = None) -> None:
        """Table-embedded version of :meth:`clear_filter_column`."""
        ...

    # ── Names and budgets ──────────────────────────────────────────────────────

    def set_sheet_named_range(self, sheet: str, name: str, address: str) -> None:
        """Register a simple sheet-local A1 named range for formula evaluation."""
        ...

    def set_budgets(
        self,
        max_instructions: int | None = 10000000,
        max_call_depth: int | None = 256,
        max_string_bytes: int | None = 16777216,
        max_array_elements: int | None = 10000000,
        max_cells: int | None = 5000000,
    ) -> None:
        """Configure deterministic VBA execution budgets. An explicit ``None``
        disables that budget; omitted ones keep their safe defaults."""
        ...

    # ── Variables ──────────────────────────────────────────────────────────────

    def variables(self) -> dict[str, Any]:
        """Return all VBA module-level variables as ``{name: value}``."""
        ...

    # Named ranges registered via ``Range("A1:B3").Name = "MyData"`` in VBA are
    # usable anywhere a range address is expected; read them back from
    # ``snapshot()["defined_names"]``.

    # ── I/O ───────────────────────────────────────────────────────────────────

    def save_workbook(self, path: str) -> None:
        """Durably save all sheets to ``.xlsx``, ``.xlsm``, or ``.ods``."""
        ...

    def save_workbook_fast(self, path: str) -> None:
        """Save disposable XLSX/XLSM output without the final filesystem sync.

        This has weaker crash/power-loss durability than ``save_workbook``.
        ODS output still uses the normal durable path. Safe-path checks remain active.
        """
        ...

    def cells_df(self) -> "pandas.DataFrame":  # type: ignore[name-defined]  # noqa: F821
        """Return the active sheet as a **pandas DataFrame** (requires pandas).

        Row indices and column indices are 1-based integers.  Missing cells are
        represented as ``None`` / ``pd.NA``.

        Raises :exc:`ImportError` if pandas is not installed.
        """
        ...

# ── Module-level functions ────────────────────────────────────────────────────

def diagnose_macro(vba_code: str, macro_name: str, workbook_path: str) -> str:
    """Return structured diagnosis JSON for a VBA macro and workbook.

    Uses strict worksheet/workbook resolution and returns the same schema as
    the CLI ``diagnose --json`` command.
    """
    ...

def run_macro(
    vba_code: str,
    macro_name: str,
    on_msgbox: str = "skip",
    timeout_ms: int | None = None,
) -> dict[tuple[int, int], Any]:
    """Run *macro_name* and return all resulting cells as ``{(row, col): value}``.

    Parameters
    ----------
    vba_code:
        Full VBA source containing the target Sub.
    macro_name:
        Name of the Sub to execute.
    on_msgbox:
        ``"skip"`` (default) or ``"error"``.
    timeout_ms:
        Optional maximum execution time in milliseconds. Raises
        :exc:`TimeoutError` when the deadline is exceeded.
    """
    ...

def load_workbook(
    path: str,
    sheet: Optional[str] = None,
    on_msgbox: str = "skip",
    max_work_units: Optional[int] = None,
    timeout_ms: Optional[int] = None,
    cancellation: Optional[ReadCancellation] = None,
    external_links: str = "preserve",
    formula_locale: Literal["en-US", "ja-JP"] = "en-US",
) -> Vm:
    """Load a workbook (``.xlsx``, ``.xls``, ``.ods``, ``.csv``, ...) into a new :class:`Vm`.

    The VBA source is **not** extracted from the file — pass it separately to
    :meth:`Vm.run`.

    Parameters
    ----------
    path:
        Path to the spreadsheet file.
    sheet:
        Sheet name to set as active.  Defaults to the first sheet.
    on_msgbox:
        ``"skip"`` (default) or ``"error"``.
    max_work_units:
        Optional conservative total read-work budget.
    timeout_ms:
        Optional maximum workbook-read time in milliseconds.
    cancellation:
        Optional :class:`ReadCancellation` handle.
    external_links:
        ``"preserve"`` (default) keeps external-link parts for round-trip only;
        ``"reject"`` fails closed; ``"drop"`` removes external-link parts on save.
    """
    ...

def read_values(
    path: str,
    sheet: Optional[str] = None,
    max_work_units: Optional[int] = None,
    timeout_ms: Optional[int] = None,
    cancellation: Optional[ReadCancellation] = None,
) -> list[list[Any]]:
    """Read one worksheet's cell values without building an editable workbook.

    Returns the same values as ``load_workbook(path, sheet).get_range(...)``
    over the sheet's used range starting at ``A1``: one list per row (row 1
    to the last used row), each as long as the last used column, ``None`` for
    empty cells. Formula cells give their cached value. Styles, formulas,
    merges and other workbook features are skipped, so this is the fastest
    way to get bulk data out of a file. Use :func:`load_workbook` to edit,
    recalculate or save.

    Parameters
    ----------
    path:
        Path to a workbook (``.xlsx``, ``.xlsm``, ``.xls``, ``.ods``, ``.csv``, ...).
    sheet:
        Sheet name (case-insensitive). Defaults to the first sheet. An unknown
        name raises :exc:`ValueError`.
    max_work_units:
        Optional conservative total read-work budget.
    timeout_ms:
        Optional maximum read time in milliseconds.
    cancellation:
        Optional :class:`ReadCancellation` handle.
    """
    ...

def decrypt_workbook(data: bytes, password: str) -> bytes:
    """Decrypt a password-protected ``.xlsx``/``.xlsm`` and return the plain package."""
    ...

def hello() -> str:
    """Return a greeting string (smoke-test helper)."""
    ...
