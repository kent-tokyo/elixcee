//! Public and internal types used by the VM.
use super::*;

#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub(super) enum PasteContent {
    #[default]
    All,
    Values,
    Formulas,
    Formats,
    ColumnWidths,
    FormulasAndNumberFormats,
    ValuesAndNumberFormats,
}

#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub(super) enum PasteOperation {
    #[default]
    None,
    Add,
    Subtract,
    Multiply,
    Divide,
}

#[derive(Debug, Default, Clone, Copy)]
pub(super) struct PasteOptions {
    pub(super) content: PasteContent,
    pub(super) operation: PasteOperation,
    pub(super) skip_blanks: bool,
    pub(super) transpose: bool,
}

#[derive(Debug, Default, Clone)]
pub(super) struct CopiedCell {
    pub(super) formula: Option<(u32, u32, String)>,
    pub(super) style_index: Option<u32>,
    pub(super) number_format: Option<String>,
    pub(super) pending_number_format: Option<String>,
    pub(super) style_attributes: Option<StyleAttrEdit>,
    pub(super) rich: Option<rich_text::RichTextCell>,
    pub(super) array_formula: bool,
    pub(super) opaque_error: bool,
}

pub(super) type CopiedCells = HashMap<(u32, u32), CopiedCell>;

/// The VM's clipboard state, populated by `.Copy` and consumed by
/// `.Paste`/`.PasteSpecial` (Milestone B6b). Values are snapshotted at copy
/// time (`cells`), not re-read from the source range at paste time — this
/// matches real Excel's copy-then-mutate-then-paste semantics now that Copy
/// and Paste can be separate statements.
#[derive(Debug, Clone)]
pub(super) struct ClipboardState {
    pub(super) source_addr: String,
    /// The sheet `.Copy` ran against (Milestone B6c2) — `.Copy` always
    /// targets `self.active_sheet`, but nothing captured that name before
    /// this was needed to look up the source sheet's merged ranges.
    pub(super) src_sheet: String,
    pub(super) rows: u32,
    pub(super) cols: u32,
    pub(super) cells: Vec<Vec<Variant>>, // [row][col], 0-based offsets from the source's top-left
    pub(super) span: SourceSpan,
    /// Full area geometry of what was copied (Milestone B7a) — `rows`/
    /// `cols` above are only the *first* area's dimensions, kept so the
    /// existing `areas.len() == 1` fast path (every pre-B7a macro) is
    /// byte-identical to before. `cells` is only ever populated when
    /// `areas.len() == 1`: a multi-area paste is diagnose-only in v1 (see
    /// `do_paste`) and never reads per-area cell values, so none are
    /// snapshotted for `areas.len() > 1`.
    pub(super) areas: Vec<Rect>,
    /// Every area's own cell snapshot, `[area_index][row][col]`, parallel
    /// to `areas` (Milestone B7c item 5) — unlike `cells` (first-area-only,
    /// and only when `areas.len() == 1`, an existing-test invariant left
    /// untouched), this is always fully populated, feeding the one
    /// multi-area Paste shape that's now actually executed (matching
    /// `Areas.Count`s, matching per-area shapes) rather than only
    /// diagnosed — see `do_paste`.
    pub(super) area_cells: Vec<Vec<Vec<Variant>>>,
    /// Formula and style metadata keyed by offset within each copied area.
    pub(super) metadata: Vec<CopiedCells>,
    pub(super) column_widths: Vec<Option<f64>>,
}

/// A 1-based inclusive `[start, end]` row or column interval (Milestone
/// B7b). Deliberately one type for both rows and columns (structurally
/// identical), not two.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Interval {
    pub start: u32,
    pub end: u32,
}

impl Interval {
    /// Clips this interval to `[lo, hi]`, returning `None` if they don't
    /// overlap at all (Milestone B7b).
    pub(super) fn clip(&self, lo: u32, hi: u32) -> Option<Interval> {
        let start = self.start.max(lo);
        let end = self.end.min(hi);
        if start <= end {
            Some(Interval { start, end })
        } else {
            None
        }
    }
}

/// Splits `[lo, hi]` into its maximal visible-only sub-intervals, given a
/// set of hidden intervals (not necessarily sorted, clipped, or
/// non-overlapping) on the same axis (Milestone B7c's `SpecialCells
/// (xlCellTypeVisible)`). Pure interval math shared by both the row and
/// column axis — see `Vm::visible_areas`.
pub(super) fn visible_runs(lo: u32, hi: u32, hidden: &[Interval]) -> Vec<Interval> {
    let mut clipped: Vec<Interval> = hidden.iter().filter_map(|iv| iv.clip(lo, hi)).collect();
    clipped.sort_by_key(|iv| iv.start);
    let mut runs = Vec::new();
    let mut cursor = lo;
    for h in &clipped {
        if h.start > cursor {
            runs.push(Interval {
                start: cursor,
                end: h.start - 1,
            });
        }
        cursor = cursor.max(h.end.saturating_add(1));
        if cursor > hi {
            break;
        }
    }
    if cursor <= hi {
        runs.push(Interval {
            start: cursor,
            end: hi,
        });
    }
    runs
}

pub(super) fn rect_has_cell(rect: Rect, row: u32, col: u32) -> bool {
    row >= rect.start_row && row <= rect.end_row && col >= rect.start_col && col <= rect.end_col
}

pub(super) fn merge_rects_have_cell(rects: &[MergeRect], row: u32, col: u32) -> bool {
    rects
        .iter()
        .any(|&((r1, c1), (r2, c2))| row >= r1 && row <= r2 && col >= c1 && col <= c2)
}

pub(super) fn special_value_matches(value: &Variant, mask: i64) -> bool {
    let bit = match value {
        Variant::Integer(_) | Variant::Float(_) | Variant::Currency(_) | Variant::Date(_) => 1,
        Variant::Str(_) => 2,
        Variant::Boolean(_) => 4,
        Variant::Error(_) => 16,
        Variant::Empty
        | Variant::Null
        | Variant::Array(_)
        | Variant::VbaArray(_)
        | Variant::Record(_) => 0,
    };
    mask & bit != 0
}

pub(super) fn same_validation_criteria(
    left: &DataValidationRule,
    right: &DataValidationRule,
) -> bool {
    left.validation_type == right.validation_type
        && left.operator == right.operator
        && left.formula1 == right.formula1
        && left.formula2 == right.formula2
        && left.allow_blank == right.allow_blank
        && left.show_input_message == right.show_input_message
        && left.prompt_title == right.prompt_title
        && left.prompt == right.prompt
        && left.show_error_message == right.show_error_message
        && left.error_style == right.error_style
        && left.error_title == right.error_title
        && left.error == right.error
}

pub(super) fn format_group_ids(
    groups: Option<&Vec<Vec<MergeRect>>>,
    row: u32,
    col: u32,
) -> Vec<usize> {
    groups
        .into_iter()
        .flatten()
        .enumerate()
        .filter_map(|(index, rects)| merge_rects_have_cell(rects, row, col).then_some(index))
        .collect()
}

/// Turns cells, sorted by row and column without repeats, into deterministic
/// maximal rectangles. Horizontal runs are formed first, then identical runs
/// on adjacent rows are merged.
pub(super) fn coalesce_cells_to_rects(cells: &[(u32, u32)]) -> Vec<Rect> {
    let mut out: Vec<Rect> = Vec::new();
    // The rectangles the row above ended in, by their columns.
    let mut previous: Vec<usize> = Vec::new();
    let mut current: Vec<usize> = Vec::new();
    for cells in cells.chunk_by(|a, b| a.0 == b.0) {
        let row = cells[0].0;
        for span in cells.chunk_by(|a, b| a.1.checked_add(1) == Some(b.1)) {
            let (start_col, end_col) = (span[0].1, span[span.len() - 1].1);
            let index = previous
                .binary_search_by_key(&start_col, |&i| out[i].start_col)
                .ok()
                .map(|found| previous[found])
                .filter(|&i| {
                    out[i].end_col == end_col && out[i].end_row.checked_add(1) == Some(row)
                })
                .unwrap_or_else(|| {
                    out.push(Rect {
                        start_row: row,
                        start_col,
                        end_row: row,
                        end_col,
                    });
                    out.len() - 1
                });
            out[index].end_row = row;
            current.push(index);
        }
        std::mem::swap(&mut previous, &mut current);
        current.clear();
    }
    out
}

/// `true` iff `unit` falls inside any interval in `intervals` (not
/// necessarily sorted or non-overlapping). Used by `set_row_hidden_on_sheet`/
/// `set_column_hidden_on_sheet` to make hiding an already-hidden unit a
/// no-op rather than pushing a redundant single-unit interval alongside the
/// interval that already covers it.
pub(super) fn interval_list_contains(intervals: &[Interval], unit: u32) -> bool {
    intervals
        .iter()
        .any(|iv| iv.start <= unit && unit <= iv.end)
}

/// Removes a single 1-based `unit` from `intervals`, splitting any interval
/// that covers it as needed: dropped entirely (a single-unit interval),
/// shrunk from whichever end `unit` sits at, or split into two flanking
/// intervals if `unit` is strictly interior. Intervals that don't cover
/// `unit` pass through unchanged. Used by `set_row_hidden_on_sheet`/
/// `set_column_hidden_on_sheet`'s unhide path -- `visible_runs` (above)
/// computes visible gaps for a *range* and discards hidden-interval
/// identity, so it isn't reusable for this single-unit, identity-preserving
/// removal.
pub(super) fn remove_unit_from_intervals(intervals: &[Interval], unit: u32) -> Vec<Interval> {
    intervals
        .iter()
        .flat_map(|iv| {
            if unit < iv.start || unit > iv.end {
                vec![*iv]
            } else if iv.start == iv.end {
                vec![]
            } else if unit == iv.start {
                vec![Interval {
                    start: unit + 1,
                    end: iv.end,
                }]
            } else if unit == iv.end {
                vec![Interval {
                    start: iv.start,
                    end: unit - 1,
                }]
            } else {
                vec![
                    Interval {
                        start: iv.start,
                        end: unit - 1,
                    },
                    Interval {
                        start: unit + 1,
                        end: iv.end,
                    },
                ]
            }
        })
        .collect()
}

/// Which rows/columns are hidden on one sheet (Milestone B7b), read from
/// XLSX's `<row hidden="1">`/`<col min=".." max=".." hidden="1">` (ODS is
/// deferred — see `docs/agent-contract.md`). Threaded into
/// `Vm.sheet_visibility` the same way `merged_ranges` already is.
#[derive(Debug, Clone, Default)]
pub struct SheetVisibility {
    pub hidden_rows: Vec<Interval>,
    pub hidden_columns: Vec<Interval>,
}

/// A whole sheet's tab visibility -- XLSX's `<sheet state="...">` (`Visible` is the
/// default when the attribute is omitted or unrecognized), NOT to be confused with
/// `SheetVisibility` above, which is per-row/per-column hidden state *within* a
/// sheet -- a different, already-shipped mechanism (Milestone B7b). Threaded from
/// `reader::WorkbookSheet::sheet_state`'s raw attribute string into `Vm.sheet_states`
/// the same way `SheetVisibility` already is into `Vm.sheet_visibility`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SheetState {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

impl SheetState {
    /// The exact XLSX `state="..."` attribute value this variant round-trips to on
    /// save -- `Visible` has none (the writer omits the attribute entirely, matching
    /// the default), so this returns `Option<&'static str>` rather than `&'static
    /// str`. Matches openpyxl's own `ws.sheet_state` string vocabulary exactly
    /// (confirmed live against openpyxl during this round's research) -- no
    /// translation needed for the Python-facing API.
    pub fn as_xml_attr(self) -> Option<&'static str> {
        match self {
            SheetState::Visible => None,
            SheetState::Hidden => Some("hidden"),
            SheetState::VeryHidden => Some("veryHidden"),
        }
    }

    /// The Python-facing string this variant reports through `sheet_state()` --
    /// unlike `as_xml_attr`, `Visible` has a real value here (`"visible"`), matching
    /// openpyxl's `ws.sheet_state` default, which is always a string never `None`.
    pub fn as_str(self) -> &'static str {
        match self {
            SheetState::Visible => "visible",
            SheetState::Hidden => "hidden",
            SheetState::VeryHidden => "veryHidden",
        }
    }

    /// Parses the raw XML `state="..."` attribute value (`WorkbookSheet::sheet_state`).
    /// Anything other than exactly `"hidden"`/`"veryHidden"` (including `"visible"`
    /// itself, a producer-written-but-redundant value some tools emit, or `None`)
    /// maps to `Visible` -- matching this attribute's own XSD default-on-absence
    /// semantics: an unrecognized value is no more meaningful than an absent one. A
    /// plain associated function rather than `impl FromStr`: this has exactly one
    /// call site (`populate_from_sheets`) and takes `Option<&str>` directly, matching
    /// the field it reads -- a trait impl would just add an `.as_deref()` dance there.
    pub fn from_attr(s: Option<&str>) -> SheetState {
        match s {
            Some("hidden") => SheetState::Hidden,
            Some("veryHidden") => SheetState::VeryHidden,
            _ => SheetState::Visible,
        }
    }
}

/// A loaded sheet's origin facts from its source file (0.10.0-A) — threaded from
/// `reader::WorkbookSheet`'s own `sheet_id`/`workbook_rel_id`/`source_part_name` fields
/// (see their doc comments) the same way `merged_ranges`/`SheetVisibility` already are,
/// via `Vm.worksheet_origins`. Exists so `save_xlsx_impl` (`src/lib.rs`) can preserve a
/// sheet's original `sheetId` on save instead of unconditionally renumbering it from
/// current position — see `docs/xlsx-worksheet-preservation-0.10.0-design.md` §2/§6 for
/// why that matters (it's the same `sheetId` `snapshot.rs`'s `stable_id` already treats
/// as the one cross-save-stable identifier a real `.xlsx` can offer).
///
/// Deliberately has no separate rename-stable "VM internal identity" field:
/// `Vm::rename_sheet` re-keys this map (and every other per-sheet map --
/// `merged_ranges`, `sheet_visibility`, `cell_style_indices`, `cell_number_formats`,
/// `protected_sheets`) atomically in one call, including updating this struct's own
/// `original_display_name` to the new name, so the sheet's lowercased name stays a
/// valid stable key across a rename -- no separate identity needed because the re-key
/// is atomic, not because rename doesn't happen.
#[derive(Debug, Clone, Default)]
pub struct WorksheetOrigin {
    pub original_sheet_id: Option<String>,
    pub original_workbook_rel_id: Option<String>,
    pub original_part_name: Option<String>,
    /// The sheet's name exactly as written in the source `<sheet name="...">`
    /// (not lowercased) -- every other per-sheet `Vm` map, including this
    /// struct's own home (`Vm.worksheet_origins`), is keyed by the
    /// lowercased name, so without this field a save had no way to recover
    /// the original casing: `Sheet1` round-tripped as `sheet1`, a visible
    /// tab-label change on every save with zero macro involvement (same
    /// class of bug as `Vm::sheet_order`, found via the same fixture).
    /// `Ensure_sheet` (backing both `Sheets.Add` and Python's `set_sheet()`) also
    /// populates this for a sheet with no loaded-file origin, from the caller's
    /// as-written name -- GitHub #2 was exactly this field being `None` for such a
    /// sheet and the writer falling back to the lowercased key instead. `None` here
    /// in practice only for `Vm::new()`'s own provisional default sheet, which
    /// `populate_from_sheets` always replaces before any save can observe it.
    pub original_display_name: Option<String>,
}

/// Evidence for the `RANGE_CONTAINS_HIDDEN_CELLS` observation (Milestone
/// B7b) — computed on demand by `Vm::hidden_cells_observation`, not stored
/// as a side channel. `hidden_rows`/`hidden_columns` are already clipped to
/// this range (not the sheet's full hidden-row/column list).
#[derive(Debug, Clone, PartialEq)]
pub struct HiddenCellsObservation {
    pub sheet: String,
    pub address: String,
    pub rows: u32,
    pub columns: u32,
    pub hidden_rows: Vec<Interval>,
    pub hidden_columns: Vec<Interval>,
    pub total_cells: u64,
    pub visible_cells: u64,
}

pub(super) fn retarget_sheet_in_object_ref(object: &mut ObjectRef, old_key: &str, new_key: &str) {
    match object {
        ObjectRef::Range(range) if range.sheet == old_key => {
            range.sheet = new_key.to_string();
        }
        ObjectRef::Worksheet(sheet) if sheet == old_key => {
            *sheet = new_key.to_string();
        }
        _ => {}
    }
}

pub(super) type FormulaAstCache = HashMap<String, HashMap<(u32, u32), CachedFormulaAst>>;

/// A bounded, explicit edit to one existing chart series. Formulas use the
/// chart XML spelling (for example `Sheet1!$A$1:$A$3`, without a leading `=`).
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct ChartSeriesEdit {
    pub name: Option<String>,
    pub categories: Option<String>,
    pub values: Option<String>,
    pub marker_symbol: Option<String>,
    pub marker_size: Option<u32>,
    pub smooth: Option<bool>,
    pub invert_if_negative: Option<bool>,
    pub deleted: Option<bool>,
    pub category_cache: Option<Vec<String>>,
    pub value_cache: Option<Vec<String>>,
}

/// A bounded request to create one chart in an existing Drawing part. The
/// writer assigns a collision-free chart part name during save.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartCreation {
    pub drawing_part: String,
    pub chart_type: String,
    pub categories: String,
    pub values: String,
    pub category_cache: Vec<Variant>,
    pub value_cache: Vec<Variant>,
    pub additional_series: Vec<ChartCreationSeries>,
    pub title: Option<String>,
    pub from_row: u32,
    pub from_col: u32,
    pub to_row: u32,
    pub to_col: u32,
    /// Name of the first series (`add_chart` calls it "Series 1").
    pub first_title: Option<String>,
    pub first_sizes: String,
    pub first_size_cache: Vec<Variant>,
    pub first_style: SeriesStyle,
    pub options: ChartOptions,
}

/// Layout choices for a chart added with `add_sheet_chart`.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct ChartOptions {
    /// Horizontal bars instead of columns.
    pub horizontal: bool,
    /// `"stacked"` or `"percentStacked"` (bar, line and area).
    pub grouping: Option<String>,
    pub x_title: Option<String>,
    pub y_title: Option<String>,
    /// Legend position `b`, `tr`, `r`, `l` or `t`; `None` hides the legend.
    pub legend: Option<String>,
    /// Size in EMUs; used only by charts anchored on one cell.
    pub size_emu: (u64, u64),
    /// Data labels on every series.
    pub labels: Option<DataLabels>,
    /// Scale, number format and visibility of the category (or x) axis.
    pub x_axis: AxisStyle,
    /// The same for the value axis.
    pub y_axis: AxisStyle,
}

/// What a chart's data labels show.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DataLabels {
    pub value: bool,
    pub category: bool,
    pub series_name: bool,
    pub percent: bool,
}

/// Settings for one chart axis; the default is Excel's automatic axis.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct AxisStyle {
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub number_format: Option<String>,
    pub hide_gridlines: bool,
    pub hidden: bool,
}

/// How one series is drawn. Colors are `RRGGBB`.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct SeriesStyle {
    pub fill: Option<String>,
    pub line: Option<String>,
    /// Line width in EMUs.
    pub line_width: Option<u32>,
    pub smooth: bool,
    /// Marker symbol such as `circle`, `square` or `none`.
    pub marker: Option<String>,
    /// Fill colors of single points, by 0-based index.
    pub points: Vec<(u32, String)>,
    /// `exp`, `linear`, `log`, `movingAvg`, `poly` or `power`.
    pub trendline: Option<String>,
    /// Draw this series as another chart type over the main one (`bar`,
    /// `line` or `area`).
    pub kind: Option<String>,
    /// Plot this series against a second value axis on the right.
    pub secondary: bool,
}

/// One series of a chart added with `add_sheet_chart`. A `title` starting
/// with `=` is a cell reference; other text is used as is.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct SheetChartSeries {
    pub values: String,
    /// Category labels, or the x values of a scatter chart.
    pub categories: String,
    pub title: Option<String>,
    /// Bubble sizes of a bubble chart.
    pub sizes: String,
    pub style: SeriesStyle,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartCreationSeries {
    pub categories: String,
    pub values: String,
    pub category_cache: Vec<Variant>,
    pub value_cache: Vec<Variant>,
    pub title: Option<String>,
    pub sizes: String,
    pub size_cache: Vec<Variant>,
    pub style: SeriesStyle,
}

/// A bounded edit to the textual title of one existing chart part.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartTitleEdit {
    pub text: String,
}

/// A bounded edit to an existing chart legend position (`b`, `tr`, `r`, `l`,
/// or `t`).
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChartLegendPositionEdit {
    pub position: String,
}

/// A bounded edit to an existing chart legend overlay flag.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ChartLegendOverlayEdit {
    pub overlay: bool,
}

/// A bounded edit to the first chart data-labels `showVal` flag.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct ChartDataLabelsEdit {
    pub show_value: Option<bool>,
    pub show_category: Option<bool>,
    pub show_series_name: Option<bool>,
    pub show_percent: Option<bool>,
    pub show_leader_lines: Option<bool>,
    pub show_bubble_size: Option<bool>,
    pub show_legend_key: Option<bool>,
    pub position: Option<String>,
    pub number_format: Option<String>,
    pub separator: Option<String>,
}

/// A bounded edit to an existing chart style (`1..=48`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ChartStyleEdit {
    pub style: u32,
}

/// A bounded edit to one existing worksheet-backed Pivot cache source.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct PivotWorksheetSourceEdit {
    pub sheet: Option<String>,
    pub reference: Option<String>,
    pub refresh_on_load: Option<bool>,
    pub field_captions: HashMap<usize, String>,
}

/// A bounded edit to one existing two-cell drawing anchor. Public API
/// coordinates are 1-based worksheet cells; OOXML marker coordinates are
/// written as zero-based offsets by the writer.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DrawingAnchorEdit {
    pub from_row: u32,
    pub from_col: u32,
    pub to_row: u32,
    pub to_col: u32,
}

pub(crate) type DrawingShapeFlipEdit = (Option<bool>, Option<bool>);

pub(super) const CELL_TILE_SIZE: u32 = 32;

pub(super) const MAX_CELL_TILES_PER_SHEET: usize = 256;

pub(super) const DENSE_TILE_CELL_THRESHOLD: usize = 128;

pub(super) const INCREMENTAL_TILE_UPDATE_MAX_CELLS: usize = 512;

/// A `None` entry is a known-empty tile. Keeping the negative result avoids
/// rescanning sparse sheets without allocating 1,024 `Variant::Empty` values.
#[derive(Clone)]
pub(super) enum CellTileValues {
    Sparse(HashMap<usize, Variant>),
    Dense(Vec<Variant>),
}

pub(super) type CellTileCache = HashMap<String, HashMap<(u32, u32), (Option<CellTileValues>, u64)>>;

/// Narrows an `ObjectRef` to its `Range` payload, or a descriptive error —
/// `Union`/`.Areas(n)`/`.SpecialCells(...)` only make sense on a Range
/// object; a `Worksheet`/`Workbook` reference reaching one of them (e.g.
/// `Union(ws, Range("A1"))` where `ws` came from `Set ws = ActiveSheet`) is
/// a real VBA type error, not a case any of the three should silently
/// mishandle.
pub(super) fn expect_range_ref(obj: ObjectRef, context: &str) -> Result<RangeRef, String> {
    match obj {
        ObjectRef::Range(r) => Ok(r),
        ObjectRef::Collection(_) => Err(format!(
            "{}: expected a Range object, got a Collection reference",
            context
        )),
        ObjectRef::Dictionary(_) => Err(format!(
            "{}: expected a Range object, got a Dictionary reference",
            context
        )),
        ObjectRef::Class(_) => Err(format!(
            "{}: expected a Range object, got a class-module reference",
            context
        )),
        ObjectRef::Worksheet(_) => Err(format!(
            "{}: expected a Range object, got a Worksheet reference",
            context
        )),
        ObjectRef::Workbook | ObjectRef::HostWorkbook(_) => Err(format!(
            "{}: expected a Range object, got a Workbook reference",
            context
        )),
        ObjectRef::Table(table) => Err(format!(
            "{}: expected a Range object, got a {} reference",
            context,
            table_type_name(&table)
        )),
        ObjectRef::Rule(rule) => Err(format!(
            "{}: expected a Range object, got a {} reference",
            context,
            rule_type_name(&rule)
        )),
        ObjectRef::AutoFilter(_) => Err(format!(
            "{}: expected a Range object, got an AutoFilter reference",
            context
        )),
        ObjectRef::Sort(sort) => Err(format!(
            "{}: expected a Range object, got a {} reference",
            context,
            sort_type_name(&sort)
        )),
        ObjectRef::Nothing => Err(OBJECT_NOT_SET.to_string()),
    }
}

/// `pending_style_copies`' shape (0.15.0-C1) -- destination cell -> source cell, per
/// sheet. Named to satisfy clippy's `type_complexity` lint, same convention as
/// `src/lib.rs`'s `StyleIndexMap`.
pub(crate) type StyleCopyMap = HashMap<String, HashMap<(u32, u32), (u32, u32)>>;

/// 0.15.0-B `set_style` fill request -- literal RGB/ARGB only, matching this phase's
/// scope decision (theme-relative color minting is 0.15.0-C's job; copying an existing
/// theme color forward when a fill isn't touched at all stays free, since `set_style`
/// only ever replaces a fill it was actually asked to touch). `color_argb` is already
/// normalized 8-hex-digit ARGB, same convention as `reader::FontEdit::color_argb` --
/// normalization from a caller-supplied 6-digit RGB happens at the Python-API boundary.
#[derive(Debug, Clone, PartialEq)]
pub struct FillEdit {
    pub color_argb: String,
}

/// One cell's accumulated `set_style` request (0.15.0-B) -- each field independently
/// `Option`, so a cell can receive font/fill/border/alignment/protection edits across
/// separate `set_style` calls before one save, all preserved. See
/// `Vm::pending_style_attrs`'s own doc comment for the merge-not-overwrite contract
/// `set_style_on_sheet` maintains when a cell already has a pending edit.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct StyleAttrEdit {
    pub font: Option<reader::FontEdit>,
    pub fill: Option<FillEdit>,
    pub border: Option<reader::BorderEdit>,
    pub alignment: Option<reader::AlignmentEdit>,
    pub protection: Option<reader::ProtectionEdit>,
    /// A named-style-by-name request (0.15.0-C1) -- e.g. `"Hyperlink"`. Unlike the other
    /// five fields (which each touch one property of the cell's OWN direct `<xf>`), this
    /// one REPLACES the whole candidate `<xf>` with a clone of the referenced
    /// `<cellStyleXfs>` entry (plus `xfId` set to point at it) before any other pending
    /// field on this same edit is applied -- matching real Excel's own behavior of baking
    /// the named style's font/fill/border/numFmt/alignment/protection directly onto the
    /// cell's `<cellXfs>` entry rather than relying on `xfId`-based inheritance alone
    /// (confirmed against `fixture4`'s real `xfId="1"` cell, which also carries that
    /// style's own `fontId="2"` explicitly). No minting fallback: applying a name this
    /// file's `<cellStyles>` doesn't define is a `resolve_pending_style_attrs` error, not
    /// a new style creation (0.15.0-C's named-style CREATE is explicitly out of scope).
    pub named_style: Option<String>,
}

/// Merges `edit`'s fields onto `existing` in place -- shared by `set_style_on_sheet`
/// (per-cell), `set_row_style_on_sheet`, and `set_column_style_on_sheet` (0.15.0-C2),
/// since all three need the identical "don't overwrite a field already pending from an
/// earlier call" contract described on `StyleAttrEdit`'s own doc comment.
pub(super) fn merge_style_attr_edit(existing: &mut StyleAttrEdit, edit: &StyleAttrEdit) {
    if let Some(font) = &edit.font {
        existing
            .font
            .get_or_insert_with(Default::default)
            .merge_from(font);
    }
    if edit.fill.is_some() {
        existing.fill = edit.fill.clone();
    }
    if let Some(border) = &edit.border {
        existing
            .border
            .get_or_insert_with(Default::default)
            .merge_from(border);
    }
    if let Some(alignment) = &edit.alignment {
        existing
            .alignment
            .get_or_insert_with(Default::default)
            .merge_from(alignment);
    }
    if let Some(protection) = &edit.protection {
        existing
            .protection
            .get_or_insert_with(Default::default)
            .merge_from(protection);
    }
    if edit.named_style.is_some() {
        existing.named_style = edit.named_style.clone();
    }
}

#[derive(Clone)]
pub(super) struct FormulaPlan {
    pub(super) cells: Vec<(u32, u32, std::sync::Arc<formula::FormulaExpr>)>,
    pub(super) order: Vec<usize>,
    pub(super) position_to_index: HashMap<(u32, u32), usize>,
    pub(super) reverse: HashMap<(u32, u32), Vec<usize>>,
    pub(super) range_dependents: Vec<((u32, u32, u32, u32), usize)>,
    /// Every formula uses only functions whose inputs `reverse` and
    /// `range_dependents` list in full, so a value edit cannot change a result
    /// the plan does not know about.
    pub(super) value_edit_safe: bool,
    /// Single-cell edits tracked since the last recalculation.
    pub(super) tracked_edits: u32,
}

pub(super) const MAX_EDIT_HISTORY: usize = 128;

#[derive(Clone)]
pub(super) struct EditHistoryState {
    pub(super) sheets: HashMap<String, CellMap>,
    pub(super) active_sheet: String,
    pub(super) next_append_rows: HashMap<String, u32>,
    pub(super) formula_ast_cache: FormulaAstCache,
    pub(super) formula_plan: HashMap<String, FormulaPlan>,
    pub(super) formula_dirty_cells: HashMap<String, HashSet<(u32, u32)>>,
    pub(super) workbook_formula_dirty: HashMap<String, HashSet<(u32, u32)>>,
    pub(super) workbook_formula_tracking_valid: bool,
    pub(super) workbook_formula_structure_dirty: bool,
    pub(super) ooxml_structural_edit_dirty: bool,
    pub(super) spill_rects: HashMap<String, HashMap<(u32, u32), SpillRect>>,
    pub(super) cell_style_indices: crate::StyleIndexMap,
    pub(super) cell_number_formats: HashMap<String, HashMap<(u32, u32), String>>,
    pub(super) pending_number_formats: HashMap<String, HashMap<(u32, u32), String>>,
    pub(super) pending_style_attrs: HashMap<String, HashMap<(u32, u32), StyleAttrEdit>>,
    pub(super) pending_style_copies: StyleCopyMap,
    pub(super) rich_text_cells: HashMap<String, HashMap<(u32, u32), rich_text::RichTextCell>>,
}

/// One undo/redo step. A plain cell edit records only the cells it can touch
/// (`Cells`), so undo history no longer copies the whole workbook on every
/// edit; anything else keeps a full snapshot (`Full`).
#[derive(Clone)]
pub(super) enum EditHistoryEntry {
    Full(Box<EditHistoryState>),
    Cells(Box<CellEditDelta>),
}

/// The pre-edit contents of the cells one edit may change on one sheet: the
/// edited rectangle plus every spill range on that sheet (an edit can clear a
/// spill). Undoing swaps them back and returns the inverse delta for redo.
#[derive(Clone)]
pub(super) struct CellEditDelta {
    pub(super) sheet: String,
    pub(super) cells: Vec<((u32, u32), Option<CellContent>)>,
    pub(super) opaque_errors: HashSet<(u32, u32)>,
    pub(super) sort_permutation: Option<range_sort::SortPermutation>,
    pub(super) rich_text: HashMap<(u32, u32), rich_text::RichTextCell>,
    /// The parsed formulas among `cells`; a cell not listed had none.
    pub(super) asts: Vec<((u32, u32), CachedFormulaAst)>,
    pub(super) spill_rects: Option<HashMap<(u32, u32), SpillRect>>,
    pub(super) active_sheet: String,
    pub(super) next_append_rows: HashMap<String, u32>,
    pub(super) ooxml_structural_edit_dirty: bool,
}

#[derive(Clone)]
pub(super) struct EditTransaction {
    pub(super) state: EditHistoryState,
    pub(super) undo_len: usize,
}

/// Where a hyperlink created by `set_hyperlink_on_sheet` points.
#[derive(Debug, Clone, PartialEq)]
pub enum HyperlinkTarget {
    /// An external address (`https://...`, `mailto:...`, a file path), stored
    /// as a `TargetMode="External"` worksheet relationship.
    Url(String),
    /// A place in this workbook, e.g. `Sheet2!A1` or a defined name.
    Location(String),
}

/// A hyperlink to write on save: target plus optional tooltip and display text.
#[derive(Debug, Clone, PartialEq)]
pub struct HyperlinkSpec {
    pub target: HyperlinkTarget,
    pub tooltip: Option<String>,
    pub display: Option<String>,
}

/// What a conditional-format rule created by `add_conditional_format_on_sheet`
/// tests. Names follow the OOXML `cfRule/@type` values.
#[derive(Debug, Clone, PartialEq)]
pub enum ConditionalFormatKind {
    /// `cellIs`: compare the cell with one or two formulas (`between`).
    CellIs {
        operator: String,
        formula1: String,
        formula2: Option<String>,
    },
    /// `expression`: a formula written for the range's top-left cell.
    Expression {
        formula: String,
    },
    /// `containsText`, `notContainsText`, `beginsWith` or `endsWith`.
    Text {
        rule_type: String,
        text: String,
    },
    DuplicateValues,
    UniqueValues,
    /// `top10`: the top (or `bottom`) `rank` items, or `rank` percent.
    Top10 {
        rank: u32,
        percent: bool,
        bottom: bool,
    },
    /// `aboveAverage`; `above == false` highlights below-average values.
    AboveAverage {
        above: bool,
        equal: bool,
    },
    /// Two (min, max) or three (min, 50th percentile, max) ARGB colors.
    ColorScale {
        colors: Vec<String>,
    },
    /// A data bar in one ARGB color.
    DataBar {
        color: String,
    },
}

/// A conditional-format rule to write on save. `style` becomes a `<dxf>` in
/// `xl/styles.xml`; color scales and data bars carry their own colors instead.
#[derive(Debug, Clone, PartialEq)]
pub struct ConditionalFormatRule {
    pub sqref: Vec<MergeRect>,
    pub kind: ConditionalFormatKind,
    pub style: Option<crate::reader::ConditionalFormatStyle>,
    pub stop_if_true: bool,
}

/// A picture to embed on save (`add_image_on_sheet`), anchored at its
/// top-left cell and sized in pixels.
#[derive(Debug, Clone, PartialEq)]
pub struct ImageSpec {
    pub data: std::sync::Arc<Vec<u8>>,
    /// `png`, `jpeg` or `gif`: the media part's extension and content type.
    pub format: &'static str,
    pub row: u32,
    pub col: u32,
    pub width_px: u32,
    pub height_px: u32,
    pub description: Option<String>,
}

/// Detects a PNG, JPEG or GIF and reads its pixel size from the header.
pub fn image_format_and_size(data: &[u8]) -> Result<(&'static str, u32, u32), String> {
    if data.len() >= 24 && data.starts_with(b"\x89PNG\r\n\x1a\n") {
        let w = u32::from_be_bytes(data[16..20].try_into().unwrap());
        let h = u32::from_be_bytes(data[20..24].try_into().unwrap());
        return Ok(("png", w, h));
    }
    if data.len() >= 10 && (data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a")) {
        let w = u16::from_le_bytes([data[6], data[7]]) as u32;
        let h = u16::from_le_bytes([data[8], data[9]]) as u32;
        return Ok(("gif", w, h));
    }
    if data.starts_with(&[0xFF, 0xD8]) {
        let mut i = 2;
        while i + 9 < data.len() {
            if data[i] != 0xFF {
                i += 1;
                continue;
            }
            let marker = data[i + 1];
            if marker == 0xFF {
                i += 1;
                continue;
            }
            let len = u16::from_be_bytes([data[i + 2], data[i + 3]]) as usize;
            // SOF0..SOF15 carry the frame size, except DHT (C4), JPG (C8), DAC (CC).
            if (0xC0..=0xCF).contains(&marker) && !matches!(marker, 0xC4 | 0xC8 | 0xCC) {
                let h = u16::from_be_bytes([data[i + 5], data[i + 6]]) as u32;
                let w = u16::from_be_bytes([data[i + 7], data[i + 8]]) as u32;
                return Ok(("jpeg", w, h));
            }
            i += 2 + len;
        }
        return Err("JPEG image has no frame header".into());
    }
    Err("image must be PNG, JPEG or GIF".into())
}

/// A legacy cell note ("comment" in openpyxl and the OOXML part name): the
/// text Excel shows in the yellow box and the author shown in its status line.
#[derive(Debug, Clone, PartialEq)]
pub struct CommentSpec {
    pub text: String,
    pub author: String,
}

/// The search settings of one `Range.Find`, kept for `FindNext`.
#[derive(Clone, Debug)]
pub(super) struct FindSettings {
    pub(super) what: String,
    pub(super) formulas: bool,
    pub(super) whole: bool,
    pub(super) by_columns: bool,
    pub(super) match_case: bool,
}

impl FindSettings {
    /// The key into a [`formula::range_cache::FindIndex`] for this search, if
    /// an index answers it: a whole cell equal to plain text.
    pub(super) fn index_text(&self) -> Option<String> {
        (self.whole && !self.what.contains(['*', '?', '~'])).then(|| self.folded(&self.what))
    }

    fn folded(&self, text: &str) -> String {
        if self.match_case {
            text.to_string()
        } else if text.is_ascii() {
            text.to_ascii_lowercase()
        } else {
            text.to_lowercase()
        }
    }

    /// The text `content` is indexed under; `None` for a cell that never
    /// matches.
    pub(super) fn indexed_text(&self, content: &CellContent) -> Option<String> {
        match (&content.formula, self.formulas) {
            (Some(formula), true) => Some(self.folded(formula)),
            _ => match &content.value {
                Variant::Empty => None,
                Variant::Str(text) => Some(self.folded(text)),
                Variant::Integer(n) => Some(n.to_string()),
                value => Some(self.folded(&vba_to_str(value))),
            },
        }
    }

    /// A test for one cell, with the pattern and a text buffer built once for
    /// the whole search.
    pub(super) fn matcher(&self) -> impl FnMut(&CellContent) -> bool + '_ {
        let fold_into = |text: &str, out: &mut Vec<char>, match_case: bool| {
            out.clear();
            if match_case {
                out.extend(text.chars());
            } else if text.is_ascii() {
                out.extend(text.bytes().map(|b| b.to_ascii_lowercase() as char));
            } else {
                out.extend(text.to_lowercase().chars());
            }
        };
        let mut pattern = Vec::new();
        fold_into(&self.what, &mut pattern, self.match_case);
        let literal = !pattern.iter().any(|c| matches!(c, '*' | '?' | '~'));
        if !self.whole && !literal {
            pattern.insert(0, '*');
            pattern.push('*');
        }
        let mut buffer = Vec::new();
        // A whole-cell search for plain ASCII text compares the text in
        // place, and numbers are formatted into one reused string.
        let plain = literal && self.whole && self.what.is_ascii();
        let mut number = String::new();
        move |content| {
            let owned;
            let text: &str = match (&content.formula, self.formulas) {
                (Some(formula), true) => formula,
                _ => match &content.value {
                    Variant::Empty => return false,
                    Variant::Str(text) => text,
                    Variant::Integer(n) => {
                        number.clear();
                        let _ = std::fmt::Write::write_fmt(&mut number, format_args!("{n}"));
                        &number
                    }
                    value => {
                        owned = vba_to_str(value);
                        &owned
                    }
                },
            };
            if plain && text.is_ascii() {
                return if self.match_case {
                    text == self.what
                } else {
                    text.eq_ignore_ascii_case(&self.what)
                };
            }
            fold_into(text, &mut buffer, self.match_case);
            match (literal, self.whole, pattern.first()) {
                (false, ..) => find_wildcard_match(&buffer, &pattern),
                (true, true, _) => buffer == pattern,
                (true, false, None) => true,
                (true, false, Some(&head)) => buffer
                    .windows(pattern.len())
                    .any(|window| window[0] == head && window == pattern.as_slice()),
            }
        }
    }
}

/// Excel's Find/Replace wildcards: `*` any run, `?` one character, `~`
/// escapes the next character.
pub(super) fn find_wildcard_match(text: &[char], pattern: &[char]) -> bool {
    match pattern.split_first() {
        None => text.is_empty(),
        Some(('*', rest)) => (0..=text.len()).any(|skip| find_wildcard_match(&text[skip..], rest)),
        Some(('?', rest)) => !text.is_empty() && find_wildcard_match(&text[1..], rest),
        Some(('~', rest)) if !rest.is_empty() => {
            text.first() == rest.first() && find_wildcard_match(&text[1..], &rest[1..])
        }
        Some((c, rest)) => text.first() == Some(c) && find_wildcard_match(&text[1..], rest),
    }
}

/// A formula's source text and its parse, shared with the `FormulaPlan`.
pub(crate) type CachedFormulaAst = (String, Option<std::sync::Arc<formula::FormulaExpr>>);
