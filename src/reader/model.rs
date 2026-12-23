//! Workbook, sheet and feature types returned by the reader.

use super::*;

/// A 1-based inclusive `((row1,col1),(row2,col2))` rect (Milestone B6c2) —
/// a private per-module alias, not a shared type, matching this codebase's
/// existing per-module `col_to_letters` duplication convention rather than
/// a cross-module `utils` dependency.
pub(super) type MergeRect = ((u32, u32), (u32, u32));

pub struct WorkbookSheet {
    pub name: String,
    pub cells: HashMap<(u32, u32), SheetCell>,
    /// The XLSX `<sheet sheetId="...">` attribute, when read from a real
    /// `.xlsx`/`.xlsm` file — `None` for `.ods` (no equivalent attribute) or
    /// if the attribute was missing. Not VBA's `CodeName` (that lives in
    /// `vbaProject.bin`, an OLE binary format this reader doesn't parse).
    pub sheet_id: Option<String>,
    /// The XLSX `xl/_rels/workbook.xml.rels` relationship id (`<sheet r:id="...">` in
    /// `xl/workbook.xml`) that resolved to this sheet's own part — `None` for `.ods` (no
    /// relationship-id concept) or if the attribute was missing. Currently computed and
    /// then discarded in `read_workbook_from_archive` (used only transiently to resolve
    /// `source_part_name` below); captured here instead so a future writer can preserve a
    /// sheet's original identity across a save rather than always renumbering positionally
    /// — see `docs/xlsx-worksheet-preservation-0.10.0-design.md` §6 (`WorksheetOrigin`).
    pub workbook_rel_id: Option<String>,
    /// The zip entry path this sheet's XML was actually read from (e.g.
    /// `"xl/worksheets/sheet3.xml"`) — `None` for `.ods`. The single most unstable of the
    /// three origin fields on this struct: `save_xlsx_impl` (`src/lib.rs`) renumbers
    /// worksheet parts sequentially by current position on every save, so this reflects
    /// the SOURCE file's naming, not necessarily what a prior elixcee save produced. See
    /// `workbook_rel_id`'s doc comment for why this is captured at all.
    pub source_part_name: Option<String>,
    /// Merged cell ranges, 1-based inclusive (Milestone B6c2) — from XLSX's
    /// `<mergeCells><mergeCell ref="..."/>` or ODS's
    /// `table:number-columns-spanned`/`table:number-rows-spanned` on the
    /// anchor cell. Empty if the sheet has no merges.
    pub merged_ranges: Vec<MergeRect>,
    /// Hidden row intervals, 1-based inclusive `(start, end)` (Milestone
    /// B7b) — from XLSX's `<row hidden="1">`. Always empty for `.ods`
    /// (deferred — see `docs/agent-contract.md`).
    pub hidden_rows: Vec<(u32, u32)>,
    /// Hidden column intervals, 1-based inclusive `(start, end)`
    /// (Milestone B7b) — from XLSX's `<col min=".." max=".." hidden="1">`.
    /// Always empty for `.ods` (deferred).
    pub hidden_columns: Vec<(u32, u32)>,
    /// Per-cell raw `s="N"` index (0-based position in `<cellXfs>`), 1-based
    /// `(row, col)` keys — kept whenever the attribute is present and parses,
    /// regardless of whether that `<xf>`'s own `numFmtId` is 0 (unlike
    /// `BufferSheet::style_ids`, which only keeps a non-zero *resolved*
    /// format id; a style index can carry font/fill/border info under a
    /// General number format, which still needs to survive a save). Lets
    /// `save_xlsx_impl` (`src/lib.rs`) re-emit each surviving cell's
    /// original `s="N"` unchanged — see `docs/xlsx-architecture.md`. Always
    /// empty for `.ods` (no `s`-index concept).
    pub raw_style_indices: HashMap<(u32, u32), u32>,
    /// Per-cell raw `<f>...</f>` formula text, 1-based `(row, col)` keys matching
    /// `cells` — the formula string exactly as written in the XML (no leading `=`),
    /// mirroring `BufferSheet::formulas` (see that field's doc comment for the shared-
    /// formula-follower-cell caveat, which applies here too). Lets `populate_from_sheets`
    /// (`src/vm/mod.rs`) keep a loaded cell's formula alive instead of flattening it to a
    /// bare cached value, which `save_xlsx_impl` would otherwise silently re-emit as a
    /// permanent literal on the very next save. Always empty for `.ods` (not parsed there).
    pub formulas: HashMap<(u32, u32), String>,
    /// Per-cell resolved number-format code string (GitHub #4: a date-formatted cell's
    /// serial number gave no way for a Python caller to tell it was a date at all) --
    /// e.g. `"m/d/yyyy"` for numFmtId 14, or a custom `<numFmt formatCode="...">` string.
    /// Resolved once at read time via `resolve_number_format` (custom formats checked
    /// first, then the built-in table) from each cell's `raw_style_indices` entry through
    /// `xl/styles.xml`'s `<cellXfs>`. Absent for a cell with no format, the General
    /// format (numFmtId 0), or an unresolvable id -- exposing `None`/no-entry rather
    /// than guessing is the same convention `BufferSheet::style_ids` already uses. Always
    /// empty for `.ods` (no equivalent parsed there).
    pub cell_number_formats: HashMap<(u32, u32), String>,
    /// The XLSX `<sheet state="...">` attribute's raw value, exactly as written --
    /// `Some("hidden")`/`Some("veryHidden")`, or `None` when the attribute is absent
    /// (the default, meaning visible) or unrecognized. Kept as the raw string here,
    /// the same way `cell_number_formats` keeps raw format-code strings rather than a
    /// resolved type -- `Vm::populate_from_sheets` is what turns this into a proper
    /// `SheetState`. Always `None` for `.ods` (no equivalent attribute).
    pub sheet_state: Option<String>,
    /// Per-row explicit height in points (P2), from `<row r=".." ht=".."
    /// customHeight="1">` -- sparse, only rows with an explicit height get an
    /// entry. `customHeight="1"` is required for `ht` to actually apply in real
    /// Excel, so a bare `ht` without it is not recorded. Always empty for `.ods`
    /// (deferred, same as `hidden_rows`).
    pub row_heights: HashMap<u32, f64>,
    /// Column width ranges in "characters" (P2), 1-based inclusive
    /// `(min, max, width)`, from `<col min=".." max=".." width=".."
    /// customWidth="1"/>` -- same `customWidth="1"`-required caveat as
    /// `row_heights`. Always empty for `.ods` (deferred, same as `hidden_columns`).
    pub column_widths: Vec<(u32, u32, f64)>,
    /// Per-row default style index (0.15.0-C2), from `<row r=".." s=".."
    /// customFormat="1">` -- `customFormat="1"` is required for `s` to mean
    /// "this row's own default style", same required-flag caveat as
    /// `row_heights`' `customHeight`. Always empty for `.ods`.
    pub row_styles: HashMap<u32, u32>,
    /// Column default-style ranges (0.15.0-C2), 1-based inclusive `(min, max,
    /// style_index)`, from `<col min=".." max=".." style=".."/>`. Always
    /// empty for `.ods`.
    pub column_styles: Vec<(u32, u32, u32)>,
    /// Tables defined on this sheet (0.16.0-A1), parsed from each `xl/tables/tableN.xml`
    /// part the sheet's own `<tableParts>` links to. Read-only: this is a pure `Vm`-side
    /// projection, not a writer input -- an unmodified table's bytes keep surviving via
    /// the existing generic unknown-part passthrough + `OpaqueWorksheetFragments::
    /// table_parts` splice exactly as before this field existed (see
    /// `internal_docs/tables-0.16.0-a-design.md` Finding 2). Structured references
    /// (`Table1[@Qty]`) are out of scope entirely -- `TableColumn::
    /// calculated_column_formula` is captured as raw, unparsed text. Always empty for
    /// `.ods` (no table concept there).
    pub tables: Vec<TableDef>,
    /// Data-validation rules defined directly inside this sheet's own XML (0.16.0-C,
    /// no separate part/relationship, unlike `tables` above). Read-only at parse time,
    /// like `tables`; `Vm::add_data_validation_on_sheet`/`remove_data_validation_on_sheet`
    /// mutate the `Vm`-side copy afterward. Always empty for `.ods`.
    pub data_validations: Vec<DataValidationRule>,
    /// Cell ranges carrying worksheet conditional-format rules. Each outer
    /// entry is one `<conditionalFormatting>` block and retains its complete
    /// `sqref` set so `xlCellTypeSameFormatConditions` can compare rule-group
    /// identity, not merely whether a cell has any conditional format.
    pub conditional_format_ranges: Vec<Vec<MergeRect>>,
    /// 1-based cells with legacy worksheet comments/notes. Comment text is
    /// intentionally not loaded: `SpecialCells(xlCellTypeComments)` only
    /// needs membership, while unknown comment-part bytes remain handled by
    /// the package passthrough layer.
    pub comment_cells: Vec<(u32, u32)>,
    /// Plain-text legacy notes (author + concatenated runs), sorted by cell.
    /// Lets the Python API read an existing note back; the writer still keeps
    /// unedited notes' original XML verbatim.
    pub comment_notes: Vec<CommentNote>,
    /// Standalone (worksheet-level) `<autoFilter>`, when present (0.16.0-B) -- `None` for
    /// a sheet with no autofilter at all, distinct from `Some` with an empty `columns`
    /// list (a bare `<autoFilter ref="...">` with no active criteria, real Excel's own
    /// shape right after turning AutoFilter on but before filtering anything). At most
    /// one per sheet, per `CT_Worksheet`'s own `maxOccurs="1"` on this child -- unlike
    /// `tables`, never a `Vec`. A table's own NESTED `<autoFilter>` is a completely
    /// separate thing (`TableDef::auto_filter_ref`/`autofilter_columns`, its own
    /// storage and write path, 0.16.0-B2) -- not this field. Always `None` for `.ods`.
    pub autofilter: Option<AutoFilterDef>,
}

/// One `<filterColumn>`'s criteria payload (0.16.0-B) -- `ST_FilterColumn`'s child
/// choice, restricted to the shapes the roadmap's own filter-type list names.
/// `colorFilter`/`iconFilter`/`dynamicFilter`/`extLst` are out of scope entirely.
#[derive(Clone, Debug, PartialEq)]
pub enum FilterCriteria {
    /// `<filters><filter val="..."/>...</filters>` -- passes if the cell's text matches
    /// ANY value in the list (Excel's checkbox-list filter).
    Values(Vec<String>),
    /// `<customFilters and="0|1"><customFilter operator="..." val="..."/>...</customFilters>`
    /// -- one or two conditions. `ST_FilterOperator` has no `between`/`notBetween` (that's
    /// a data-validation-only operator set, confirmed against real generated bytes, not
    /// assumed from `DataValidationRule`'s own operator list) -- a numeric/date "between"
    /// range is two conditions joined by `and=true` instead.
    Custom {
        op1: String,
        val1: String,
        and: bool,
        op2: Option<String>,
        val2: Option<String>,
    },
    /// `<filters blank="1"/>`.
    Blank,
    /// `<top10 top="0|1" percent="0|1" val="N"/>` -- `top=false` means bottom-N, not
    /// "not top-N" (real Excel's own "Top 10" dialog has a Top/Bottom toggle).
    Top10 { top: bool, percent: bool, val: f64 },
    /// `<filters calendarType="..."><dateGroupItem .../>...</filters>` -- passes if the
    /// cell's date decomposes to match ANY item (each item's absent fields are
    /// wildcards, which is also how `dateTimeGrouping`'s own granularity is implied
    /// without needing to interpret that attribute during evaluation).
    DateGroup(Vec<DateGroupItem>),
}

/// One `<dateGroupItem>` -- absent fields are wildcards for matching (0.16.0-B).
#[derive(Clone, Debug, PartialEq)]
pub struct DateGroupItem {
    pub year: Option<i32>,
    pub month: Option<u32>,
    pub day: Option<u32>,
    pub hour: Option<u32>,
    pub minute: Option<u32>,
    pub second: Option<u32>,
    pub date_time_grouping: String,
}

/// One `<filterColumn>` record (0.16.0-B), parsed from a raw span `extract_records`
/// isolates inside an `<autoFilter>`. `raw_span`/`dirty` mirror `DataValidationRule`'s
/// own write-time-source-of-truth pattern: `Some(raw_span)` with `dirty=false` means
/// "untouched since load, re-emit these exact bytes" (preserves anything this struct
/// doesn't model, e.g. a real `extLst`); `Some(raw_span)` with `dirty=true` means "only
/// `colId` moved, patch just that attribute via `with_attr`"; `None` means "built fresh
/// from `criteria` by a `set_*_filter` call, nothing to preserve."
#[derive(Clone, Debug, PartialEq)]
pub struct FilterColumn {
    /// 0-based, relative to the autofilter's own `ref` left edge -- NOT the same
    /// convention as VBA's `RangeAutoFilter` `Field` (1-based). Confirmed against real
    /// generated bytes: `colId="0"` is the leftmost column of `ref`.
    pub col_offset: u32,
    pub hidden_button: bool,
    /// Defaults to `true` -- every real `<filterColumn>` seen has `showButton="1"`
    /// (or omits it, which real Excel/openpyxl both treat as shown).
    pub show_button: bool,
    pub criteria: FilterCriteria,
    pub raw_span: Option<String>,
    pub dirty: bool,
}

/// A parsed standalone `<autoFilter>` (0.16.0-B), read from a sheet's own XML (no
/// separate part/relationship, unlike `TableDef`).
#[derive(Clone, Debug, PartialEq)]
pub struct AutoFilterDef {
    /// 1-based inclusive `(top-left, bottom-right)`, header row (`ref_range.0.0`)
    /// included -- same convention as `TableDef::ref_range`. AutoFilter never hides the
    /// header row itself (`Stmt::RangeAutoFilter`'s own real VBA behavior, carried
    /// forward here).
    pub ref_range: MergeRect,
    pub columns: Vec<FilterColumn>,
}

/// A bounded chart projection for browser integrations. This is deliberately a
/// source-range/appearance summary, not a lossless chart model: unsupported chart
/// features remain in the opaque OOXML passthrough path rather than being guessed.
#[derive(Clone, Debug, PartialEq)]
pub struct ChartDef {
    /// 1-based inclusive source range including the header row and category column.
    pub ref_range: MergeRect,
    pub chart_type: String,
    pub title: String,
    /// Optional category (horizontal) axis title recovered from the chart XML.
    pub x_axis_title: Option<String>,
    /// Optional value (vertical) axis title recovered from the chart XML.
    pub y_axis_title: Option<String>,
    pub legend: bool,
    /// Explicit RGB colors recovered from each supported chart series.
    pub series_colors: Vec<String>,
    pub width_cols: u32,
    pub height_rows: u32,
}

/// A bounded legacy comment/note projection for the WASM/browser reader.
#[derive(Clone, Debug, PartialEq)]
pub struct CommentNote {
    pub cell: (u32, u32),
    pub author: String,
    pub text: String,
}

/// A bounded worksheet freeze-pane projection for browser/editor integrations.
#[derive(Clone, Debug, PartialEq)]
pub struct FreezePane {
    pub rows: u32,
    pub cols: u32,
}

/// A bounded worksheet conditional-format rule projection.
#[derive(Clone, Debug, PartialEq)]
pub struct ConditionalFormatDef {
    pub sqref: Vec<MergeRect>,
    pub rule_type: String,
    pub operator: Option<String>,
    pub formula1: String,
    pub formula2: Option<String>,
    pub priority: Option<u32>,
    pub stop_if_true: bool,
    pub dxf_id: Option<u32>,
    pub dxf: Option<ConditionalFormatStyle>,
}

/// The small common subset of a differential format that the JS writer can emit.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct ConditionalFormatStyle {
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub font_color: Option<String>,
    pub fill_color: Option<String>,
}

/// Common cell style properties projected for the browser writer.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct CellStyleDef {
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub font_color: Option<String>,
    pub fill_color: Option<String>,
    pub border_bottom: Option<String>,
    pub border_bottom_color: Option<String>,
    pub border_left: Option<String>,
    pub border_left_color: Option<String>,
    pub border_right: Option<String>,
    pub border_right_color: Option<String>,
    pub border_top: Option<String>,
    pub border_top_color: Option<String>,
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    pub wrap_text: Option<bool>,
}
