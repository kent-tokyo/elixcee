use crate::CellMap;
use std::cell::RefCell;
use std::cmp::Ordering;
use std::collections::HashMap;
use std::time::Instant;

use regex::Regex;

use super::ast::{BinOpKind, FormulaExpr};
use super::parser::{ARRAY_LITERAL_FN, INDEX_RANGE_FN, UNION_FN};
use super::workbook::SHEET_ROW_STRIDE;
use crate::types::{MAX_ARRAY_ELEMENTS, days_in_month, is_leap, serial_to_ymd};
use crate::vm::ThinVec;
use crate::vm::{CellContent, ExcelError, Variant};

/// Longest text a formula may build (the same as the VBA string budget).
/// Excel's own limit is 32,767 characters; this only stops formulas from
/// allocating gigabytes.
pub(super) const MAX_FORMULA_TEXT_BYTES: usize = 16 * 1024 * 1024;

pub(super) fn text_too_long(bytes: usize) -> bool {
    bytes > MAX_FORMULA_TEXT_BYTES
}
use std::rc::Rc;

mod aggregate;
mod arrays;
mod basic;
mod bessel;
mod combinatorics;
mod database;
mod datetime;
mod engineering;
mod excel_num;
mod financial;
mod info;
mod lambda;
mod lookup;
mod math;
mod numeric;
mod operators;
pub(crate) mod range_cache;
mod reference;
mod statistics;
mod text_arrays;
mod text_fns;
mod text_number;
mod units;
mod volatile;
use aggregate::*;
use arrays::*;
use basic::*;
use combinatorics::*;
use database::*;
use datetime::*;
use engineering::*;
use excel_num::*;
use financial::*;
pub(crate) use info::*;
pub(crate) use lambda::*;
pub(crate) use lookup::*;
use math::*;
use numeric::*;
use operators::*;
pub(crate) use reference::*;
use statistics::*;
pub(crate) use text_arrays::*;
use text_fns::*;
use text_number::*;
pub(crate) use volatile::*;

// ── LET/LAMBDA name-binding stack ────────────────────────────────────────────
// A stack of binding frames; each frame is pushed by LET or a lambda call.

thread_local! {
    static BINDINGS: RefCell<Vec<Frame>> = const { RefCell::new(vec![]) };
    static SHEET_CONTEXT: RefCell<(usize, usize)> = const { RefCell::new((1, 1)) };
    static DEADLINE: std::cell::Cell<Option<Instant>> = const { std::cell::Cell::new(None) };
    /// The (row, col) of the cell whose formula is being evaluated, for
    /// `ROW()`/`COLUMN()` without an argument.
    static CALLER_CELL: std::cell::Cell<Option<(u32, u32)>> = const { std::cell::Cell::new(None) };
    static IMPLICIT_INTERSECTION: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    /// Workbook recalculation stacks sheets at row offsets; INDIRECT needs
    /// them to resolve a reference built from text (`"Sheet2!A1"`).
    static SHEET_OFFSETS: RefCell<Option<IndirectSheets>> = const { RefCell::new(None) };
    /// Hidden and filtered rows of every sheet, for SUBTOTAL and AGGREGATE.
    static HIDDEN_ROWS: RefCell<Option<Rc<HiddenRows>>> = const { RefCell::new(None) };
}

/// Rows a host has hidden, so SUBTOTAL can skip rows a filter hides and
/// SUBTOTAL 101-111 / AGGREGATE options 1, 3, 5 and 7 can skip every hidden
/// row. Sheet names are lower case; row spans are 1-based and inclusive.
#[derive(Debug, Default)]
pub(crate) struct HiddenRows {
    /// The sheet whose cells a non-workbook evaluation reads.
    pub host: String,
    pub sheets: HashMap<String, SheetHiddenRows>,
}

#[derive(Debug, Default)]
pub(crate) struct SheetHiddenRows {
    /// Hidden rows, for any reason.
    pub hidden: Vec<(u32, u32)>,
    /// Data rows under an active filter: a hidden row inside one of these
    /// spans was hidden by the filter.
    pub filter_spans: Vec<(u32, u32)>,
}

/// Which hidden rows an aggregate skips.
#[derive(Clone, Copy, PartialEq)]
enum RowSkip {
    None,
    /// Rows hidden by a filter (SUBTOTAL 1-11).
    Filtered,
    /// Every hidden row (SUBTOTAL 101-111, AGGREGATE options 1/3/5/7).
    Hidden,
}

/// Keeps `rows` as the hidden-row context until dropped.
pub(crate) struct HiddenRowsGuard {
    previous: Option<Rc<HiddenRows>>,
}

impl HiddenRowsGuard {
    pub(crate) fn set(rows: Option<Rc<HiddenRows>>) -> Self {
        let previous = HIDDEN_ROWS.with(|context| context.replace(rows));
        Self { previous }
    }
}

impl Drop for HiddenRowsGuard {
    fn drop(&mut self) {
        let previous = self.previous.take();
        HIDDEN_ROWS.with(|context| *context.borrow_mut() = previous);
    }
}

fn in_spans(spans: &[(u32, u32)], row: u32) -> bool {
    spans.iter().any(|&(start, end)| start <= row && row <= end)
}

/// A predicate telling whether an evaluator row is skipped under `skip`, or
/// `None` when no row can be (no context, or nothing hidden).
fn hidden_row_filter(skip: RowSkip) -> Option<impl Fn(u32) -> bool> {
    if skip == RowSkip::None {
        return None;
    }
    let rows = HIDDEN_ROWS.with(|context| context.borrow().clone())?;
    if rows.sheets.values().all(|sheet| sheet.hidden.is_empty()) {
        return None;
    }
    let offsets =
        SHEET_OFFSETS.with(|context| context.borrow().as_ref().map(|s| Rc::clone(&s.offsets)));
    Some(move |row: u32| {
        let (sheet, local) = match &offsets {
            Some(offsets) => {
                let stride = crate::formula::workbook::SHEET_ROW_STRIDE;
                let base = row - row % stride;
                match offsets.iter().find(|(_, offset)| **offset == base) {
                    Some((name, _)) => (name.as_str(), row - base),
                    None => return false,
                }
            }
            None => (rows.host.as_str(), row),
        };
        let Some(state) = rows.sheets.get(sheet) else {
            return false;
        };
        if !in_spans(&state.hidden, local) {
            return false;
        }
        skip == RowSkip::Hidden || in_spans(&state.filter_spans, local)
    })
}

#[derive(Clone)]
struct IndirectSheets {
    host_offset: u32,
    offsets: Rc<HashMap<String, u32>>,
    /// Remapped formulas by stacked position, for `A1#` (ANCHORARRAY).
    anchors: Rc<HashMap<(u32, u32), FormulaExpr>>,
}

/// Runs `f` with the row offset of every sheet (keyed by lower-case name)
/// and of the formula's host sheet, so INDIRECT can resolve sheet names, and
/// with the workbook's remapped formulas for spill references.
pub(crate) fn with_sheet_offsets<T>(
    host_offset: u32,
    offsets: &Rc<HashMap<String, u32>>,
    anchors: &Rc<HashMap<(u32, u32), FormulaExpr>>,
    f: impl FnOnce() -> T,
) -> T {
    SHEET_OFFSETS.with(|context| {
        let previous = context.replace(Some(IndirectSheets {
            host_offset,
            offsets: Rc::clone(offsets),
            anchors: Rc::clone(anchors),
        }));
        let result = f();
        *context.borrow_mut() = previous;
        result
    })
}

#[derive(Clone)]
enum BindingValue {
    Value(Variant),
    Omitted,
}

/// The names one LAMBDA call or LET binds. They are few, so a list is
/// cheaper than a hash table built for every element MAP or REDUCE visits.
#[derive(Clone, Default)]
struct Frame(Vec<(String, BindingValue)>);

impl Frame {
    fn insert(&mut self, name: String, value: BindingValue) {
        match self.0.iter_mut().find(|(known, _)| *known == name) {
            Some((_, slot)) => *slot = value,
            None => self.0.push((name, value)),
        }
    }

    fn get(&self, name: &str) -> Option<&BindingValue> {
        self.0
            .iter()
            .find(|(known, _)| known == name)
            .map(|(_, value)| value)
    }
}

pub(crate) fn with_sheet_context<T>(
    sheet_number: usize,
    sheet_count: usize,
    f: impl FnOnce() -> T,
) -> T {
    SHEET_CONTEXT.with(|context| {
        let previous = *context.borrow();
        *context.borrow_mut() = (sheet_number.max(1), sheet_count.max(1));
        let result = f();
        *context.borrow_mut() = previous;
        result
    })
}

/// Runs `f` with a time limit that LAMBDA calls check, so a formula such as a
/// SCAN over large arrays cannot outlast the host's deadline.
pub(crate) fn with_deadline<T>(deadline: Option<Instant>, f: impl FnOnce() -> T) -> T {
    let previous = DEADLINE.with(|cell| cell.replace(deadline));
    let result = f();
    DEADLINE.with(|cell| cell.set(previous));
    result
}

/// Comparisons or multiplications one function call may take.
const MAX_PAIR_WORK: usize = 1_000_000_000;

/// Whether a `rows` x `cols` result is past the array limit. Checked before
/// the result is allocated: a failed allocation aborts the process.
fn array_too_large(rows: usize, cols: usize) -> bool {
    rows.saturating_mul(cols) > MAX_ARRAY_ELEMENTS
}

/// Bytes the values collected into one result array may hold. The element
/// limit alone lets each element be a long string or a whole array.
const MAX_FORMULA_ARRAY_BYTES: u64 = 512 * 1024 * 1024;

/// Running size of an array under construction.
#[derive(Default)]
struct ArrayBytes(u64);

impl ArrayBytes {
    fn add(&mut self, value: &Variant) -> Result<(), String> {
        let slot = std::mem::size_of::<Variant>() as u64;
        self.0 = self
            .0
            .saturating_add(slot + crate::vm::retained_size(value));
        if self.0 > MAX_FORMULA_ARRAY_BYTES {
            return Err(format!(
                "formula array is larger than {MAX_FORMULA_ARRAY_BYTES} bytes"
            ));
        }
        Ok(())
    }

    fn keep(&mut self, value: Variant) -> Result<Variant, String> {
        self.add(&value)?;
        Ok(value)
    }
}

fn array_limit_error(name: &str) -> String {
    format!("{name}: result is larger than {MAX_ARRAY_ELEMENTS} elements")
}

fn check_formula_deadline() -> Result<(), String> {
    match DEADLINE.with(std::cell::Cell::get) {
        Some(deadline) if Instant::now() >= deadline => {
            Err("TIMEOUT: formula evaluation exceeded the configured deadline".to_string())
        }
        _ => Ok(()),
    }
}

/// Runs `f` with `(row, col)` as the cell that holds the formula, so
/// `ROW()` and `COLUMN()` report its position (1 when no cell is known).
pub(crate) fn with_caller_cell<T>(row: u32, col: u32, f: impl FnOnce() -> T) -> T {
    let previous = CALLER_CELL.with(|cell| cell.replace(Some((row, col))));
    let result = f();
    CALLER_CELL.with(|cell| cell.set(previous));
    result
}

/// Runs `f` with ranges intersected implicitly (or not) wherever a formula
/// wants one value, as for a formula that is not an array formula.
pub(crate) fn with_implicit_intersection<T>(on: bool, f: impl FnOnce() -> T) -> T {
    let previous = IMPLICIT_INTERSECTION.replace(on);
    let result = f();
    IMPLICIT_INTERSECTION.set(previous);
    result
}

fn implicit_intersection() -> bool {
    IMPLICIT_INTERSECTION.get()
}

/// Functions whose arguments stay arrays in a formula that is not an array
/// formula.
fn takes_arrays(name: &str) -> bool {
    matches!(
        name,
        "SUMPRODUCT"
            | "SUMX2MY2"
            | "SUMX2PY2"
            | "SUMXMY2"
            | "MMULT"
            | "MINVERSE"
            | "MDETERM"
            | "TRANSPOSE"
            | "LOOKUP"
            | "INDEX"
            | "MATCH"
            | "FREQUENCY"
            | "LINEST"
            | "LOGEST"
            | "TREND"
            | "GROWTH"
            | "CORREL"
            | "PEARSON"
            | "COVAR"
            | "COVARIANCE.P"
            | "COVARIANCE.S"
            | "SLOPE"
            | "INTERCEPT"
            | "RSQ"
            | "STEYX"
            | "FORECAST"
            | "FORECAST.LINEAR"
            | "TTEST"
            | "T.TEST"
            | "CHITEST"
            | "CHISQ.TEST"
            | "FTEST"
            | "F.TEST"
            | "PROB"
            | "AGGREGATE"
    ) || returns_dynamic_array(name)
}

/// Dynamic array functions, whose array results are never cut down.
fn returns_dynamic_array(name: &str) -> bool {
    matches!(
        name,
        "FILTER"
            | "SORT"
            | "SORTBY"
            | "UNIQUE"
            | "SEQUENCE"
            | "RANDARRAY"
            | "XLOOKUP"
            | "XMATCH"
            | "LET"
            | "LAMBDA"
            | "MAP"
            | "REDUCE"
            | "SCAN"
            | "BYROW"
            | "BYCOL"
            | "MAKEARRAY"
            | "TAKE"
            | "DROP"
            | "CHOOSECOLS"
            | "CHOOSEROWS"
            | "VSTACK"
            | "HSTACK"
            | "TOCOL"
            | "TOROW"
            | "WRAPROWS"
            | "WRAPCOLS"
            | "EXPAND"
            | "TEXTSPLIT"
            | "GROUPBY"
            | "PIVOTBY"
            | "ANCHORARRAY"
    )
}

/// The cells `expr` refers to, when it is a reference: a range, or the whole
/// row or column of a range that `INDEX` picks.
fn referenced_area(expr: &FormulaExpr, cells: &CellMap) -> Option<(u32, u32, u32, u32)> {
    match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => Some((*c1, *r1, *c2, *r2)),
        FormulaExpr::FuncCall { name, args } if name == INDEX_RANGE_FN => {
            index_range_bounds(args, cells).ok()
        }

        FormulaExpr::FuncCall { name, args }
            if name == "INDEX" && (2..=3).contains(&args.len()) =>
        {
            let FormulaExpr::Range { c1, r1, c2, r2, .. } = args[0] else {
                return None;
            };
            let part = |arg: Option<&FormulaExpr>| match arg {
                None | Some(FormulaExpr::Omitted) => Some(0),
                Some(arg) => to_float(&evaluate(arg, cells).ok()?)
                    .ok()
                    .filter(|n| *n >= 0.0 && *n <= f64::from(u32::MAX))
                    .map(|n| n as u32),
            };
            let (mut row, mut col) = (part(args.get(1))?, part(args.get(2))?);
            // With one row, the only number picks the column.
            if args.len() == 2 && r1 == r2 {
                (row, col) = (0, row);
            }
            let (top, left) = (r1.min(r2), c1.min(c2));
            if (row != 0 && col != 0) || row > r1.abs_diff(r2) + 1 || col > c1.abs_diff(c2) + 1 {
                return None;
            }
            let (r1, r2) = match row {
                0 => (top, r1.max(r2)),
                row => (top + row - 1, top + row - 1),
            };
            let (c1, c2) = match col {
                0 => (left, c1.max(c2)),
                col => (left + col - 1, left + col - 1),
            };
            Some((c1, r1, c2, r2))
        }
        _ => None,
    }
}

fn index_range_bounds(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<(u32, u32, u32, u32), ExcelError> {
    let bounds = |expr: &FormulaExpr| match expr {
        FormulaExpr::CellRef { col, row, .. } => Ok((*col, *row, *col, *row)),
        FormulaExpr::Range { c1, r1, c2, r2, .. } => Ok((
            (*c1).min(*c2),
            (*r1).min(*r2),
            (*c1).max(*c2),
            (*r1).max(*r2),
        )),
        // Another `INDEX` can name either end.
        expr => referenced_area(expr, cells).ok_or(ExcelError::Value),
    };
    let [start, FormulaExpr::FuncCall { args: index, .. }] = args else {
        return Err(ExcelError::Value);
    };
    let [source, row, rest @ ..] = index.as_slice() else {
        return Err(ExcelError::Value);
    };
    if rest.len() > 2 {
        return Err(ExcelError::Value);
    }
    let (left, top, right, bottom) = bounds(source)?;
    let offset = |arg: &FormulaExpr| {
        let value = evaluate(arg, cells).map_err(|_| ExcelError::Value)?;
        if let Variant::Error(error) = value {
            return Err(error);
        }
        let number = to_float(&value).map_err(|_| ExcelError::Value)?;
        if !number.is_finite() || number < 0.0 || number.fract() != 0.0 {
            return Err(ExcelError::Value);
        }
        Ok(number as u32)
    };
    let first = offset(row)?;
    let (row, col) = match rest.first() {
        None if top == bottom => (0, first),
        None => (first, 0),
        Some(col) => (first, offset(col)?),
    };
    if row > bottom - top + 1
        || col > right - left + 1
        || (rest.len() == 2 && offset(&rest[1])? != 1)
    {
        return Err(ExcelError::Ref);
    }
    let (c1, r1, c2, r2) = bounds(start)?;
    if r1.saturating_sub(1) / SHEET_ROW_STRIDE != top.saturating_sub(1) / SHEET_ROW_STRIDE {
        return Err(ExcelError::Value);
    }
    let selected_c1 = if col == 0 { left } else { left + col - 1 };
    let selected_c2 = if col == 0 { right } else { selected_c1 };
    let selected_r1 = if row == 0 { top } else { top + row - 1 };
    let selected_r2 = if row == 0 { bottom } else { selected_r1 };
    Ok((
        c1.min(selected_c1),
        r1.min(selected_r1),
        c2.max(selected_c2),
        r2.max(selected_r2),
    ))
}

/// What a formula that is not an array formula shows for an array result.
fn intersected_result(expr: &FormulaExpr, value: Variant, cells: &CellMap) -> Variant {
    if !matches!(value, Variant::Array(_))
        || matches!(expr, FormulaExpr::FuncCall { name, .. }
            if name == UNION_FN || returns_dynamic_array(name))
    {
        return value;
    }
    if let Some(area) = referenced_area(expr, cells) {
        return intersected_cell(area, cells).unwrap_or(Variant::Error(ExcelError::Value));
    }
    match value {
        Variant::Array(values) => values.into_iter().next().unwrap_or(Variant::Empty),
        value => value,
    }
}

fn caller_cell() -> (u32, u32) {
    CALLER_CELL.with(|cell| cell.get()).unwrap_or((1, 1))
}

fn sheet_context() -> (usize, usize) {
    SHEET_CONTEXT.with(|context| *context.borrow())
}

fn push_bindings(frame: Frame) {
    BINDINGS.with(|b| b.borrow_mut().push(frame));
}

fn pop_bindings() {
    BINDINGS.with(|b| {
        b.borrow_mut().pop();
    });
}

fn lookup_binding(name: &str) -> Option<Variant> {
    BINDINGS.with(|b| {
        let stack = b.borrow();
        for frame in stack.iter().rev() {
            if let Some(value) = frame.get(name) {
                return Some(match value {
                    BindingValue::Value(value) => value.clone(),
                    BindingValue::Omitted => Variant::Empty,
                });
            }
        }
        None
    })
}

fn binding_is_omitted(name: &str) -> bool {
    BINDINGS.with(|b| {
        let stack = b.borrow();
        for frame in stack.iter().rev() {
            if let Some(value) = frame.get(name) {
                return matches!(value, BindingValue::Omitted);
            }
        }
        false
    })
}

/// Does `expr` contain a sheet-qualified reference (`Sheet2!A1`) anywhere in
/// its tree? `cells` is intentionally a single-sheet map. The fast evaluator
/// rejects a qualified reference before any range helper can accidentally read
/// the host sheet. Workbook callers use `formula::workbook`, which builds an
/// explicit dependency order and remaps each referenced sheet before calling
/// this evaluator.
pub(crate) fn references_another_sheet(expr: &FormulaExpr) -> bool {
    match expr {
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted => false,
        FormulaExpr::CellRef { sheet, .. } => sheet.is_some(),
        FormulaExpr::Range { sheet, .. } => sheet.is_some(),
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            references_another_sheet(lhs) || references_another_sheet(rhs)
        }
        FormulaExpr::UnaryMinus(inner) => references_another_sheet(inner),
        FormulaExpr::FuncCall { args, .. } => args.iter().any(references_another_sheet),
        FormulaExpr::Call { callee, args } => {
            references_another_sheet(callee) || args.iter().any(references_another_sheet)
        }
    }
}

/// Rows/columns actually used per sheet band, so whole-column (`A:A`) and
/// whole-row (`1:1`) references are evaluated over the used part of the
/// sheet instead of a million empty cells. A band is `stride` rows wide:
/// the workbook evaluator stacks sheets `stride` rows apart, a single sheet
/// is band 0.
#[derive(Default)]
pub(crate) struct UsedExtent {
    stride: u32,
    max_row: HashMap<u32, u32>,
    max_col: HashMap<u32, u32>,
}

impl UsedExtent {
    pub(crate) fn of(cells: &CellMap, stride: u32) -> Self {
        let mut extent = UsedExtent {
            stride: stride.max(1),
            ..Default::default()
        };
        // One band covers the whole sheet: the map keeps the answer.
        if stride == u32::MAX {
            if let Some((row, col)) = cells.used_ends() {
                extent.max_row.insert(0, row);
                extent.max_col.insert(0, col);
            }
            return extent;
        }
        for (row, col) in cells.row_ends() {
            let band = row.saturating_sub(1) / extent.stride;
            let r = extent.max_row.entry(band).or_insert(0);
            *r = (*r).max(row);
            let c = extent.max_col.entry(band).or_insert(0);
            *c = (*c).max(col);
        }
        extent
    }

    fn band(&self, row: u32) -> u32 {
        row.saturating_sub(1) / self.stride
    }
}

const GRID_ROWS: u32 = 1_048_576;
const GRID_COLS: u32 = 16_384;

pub(crate) fn is_whole_line(expr: &FormulaExpr) -> bool {
    match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            r1.abs_diff(*r2) + 1 >= GRID_ROWS || c1.abs_diff(*c2) + 1 >= GRID_COLS
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => is_whole_line(lhs) || is_whole_line(rhs),
        FormulaExpr::UnaryMinus(inner) => is_whole_line(inner),
        FormulaExpr::FuncCall { args, .. } => args.iter().any(is_whole_line),
        FormulaExpr::Call { callee, args } => {
            is_whole_line(callee) || args.iter().any(is_whole_line)
        }
        _ => false,
    }
}

/// Clamps every whole-column/whole-row range in `expr` to the used part of
/// its sheet. Reference-shape functions (`ROWS`, `COLUMNS`, `ROW`,
/// `COLUMN`, `AREAS`, `ISREF`, `CELL`) and the reference argument of
/// `INDEX`/`OFFSET` keep the full range: they read its shape or address
/// single cells without materialising it.
pub(crate) fn clamp_whole_lines(expr: &FormulaExpr, extent: &UsedExtent) -> FormulaExpr {
    match expr {
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            abs_c1,
            abs_r1,
            abs_c2,
            abs_r2,
            sheet,
        } => {
            let (rlo, rhi) = (*r1.min(r2), *r1.max(r2));
            let (clo, chi) = (*c1.min(c2), *c1.max(c2));
            let band = extent.band(rlo);
            let mut new_rhi = rhi;
            let mut new_chi = chi;
            if rhi - rlo + 1 >= GRID_ROWS {
                let used = extent.max_row.get(&band).copied().unwrap_or(rlo);
                new_rhi = used.clamp(rlo, rhi);
            }
            if chi - clo + 1 >= GRID_COLS {
                let used = extent.max_col.get(&band).copied().unwrap_or(clo);
                new_chi = used.clamp(clo, chi);
            }
            FormulaExpr::Range {
                c1: clo,
                r1: rlo,
                c2: new_chi,
                r2: new_rhi,
                abs_c1: *abs_c1,
                abs_r1: *abs_r1,
                abs_c2: *abs_c2,
                abs_r2: *abs_r2,
                sheet: sheet.clone(),
            }
        }
        FormulaExpr::BinOp { op, lhs, rhs } => FormulaExpr::BinOp {
            op: op.clone(),
            lhs: Box::new(clamp_whole_lines(lhs, extent)),
            rhs: Box::new(clamp_whole_lines(rhs, extent)),
        },
        FormulaExpr::UnaryMinus(inner) => {
            FormulaExpr::UnaryMinus(Box::new(clamp_whole_lines(inner, extent)))
        }
        FormulaExpr::FuncCall { name, args } => {
            let keep_all = matches!(
                name.as_str(),
                "ROWS" | "COLUMNS" | "ROW" | "COLUMN" | "AREAS" | "ISREF" | "CELL"
            );
            let keep_first = matches!(name.as_str(), "INDEX" | "OFFSET");
            FormulaExpr::FuncCall {
                name: name.clone(),
                args: args
                    .iter()
                    .enumerate()
                    .map(|(i, arg)| {
                        let shape_only = matches!(arg, FormulaExpr::Range { .. })
                            && (keep_all || (keep_first && i == 0));
                        if shape_only {
                            arg.clone()
                        } else {
                            clamp_whole_lines(arg, extent)
                        }
                    })
                    .collect(),
            }
        }
        FormulaExpr::Call { callee, args } => FormulaExpr::Call {
            callee: Box::new(clamp_whole_lines(callee, extent)),
            args: args.iter().map(|a| clamp_whole_lines(a, extent)).collect(),
        },
        other => other.clone(),
    }
}

/// Evaluates a cell's whole formula (errors become `#VALUE!`, see
/// `evaluate_cell`), with whole-column/whole-row ranges
/// clamped to the used area of `cells` first (see `UsedExtent`).
pub(crate) fn evaluate_formula(expr: &FormulaExpr, cells: &CellMap) -> Result<Variant, String> {
    if !is_whole_line(expr) {
        return evaluate_cell(expr, cells);
    }
    evaluate_cell(
        &clamp_whole_lines(expr, &UsedExtent::of(cells, u32::MAX)),
        cells,
    )
}

/// `evaluate_formula` for a recalculation loop: the used extent is computed
/// at most once per loop (into `extent`), and only if some formula needs it.
pub(crate) fn evaluate_formula_lazy(
    expr: &FormulaExpr,
    cells: &CellMap,
    extent: &std::cell::OnceCell<UsedExtent>,
) -> Result<Variant, String> {
    if !is_whole_line(expr) {
        return evaluate_cell(expr, cells);
    }
    let extent = extent.get_or_init(|| UsedExtent::of(cells, u32::MAX));
    evaluate_cell(&clamp_whole_lines(expr, extent), cells)
}

/// Implicit intersection: a one-column or one-row range used as a single
/// value stands for its cell in the formula's own row or column.
fn intersected_cell((c1, r1, c2, r2): (u32, u32, u32, u32), cells: &CellMap) -> Option<Variant> {
    let (row, col) = CALLER_CELL.with(|cell| cell.get())?;
    // Sheets of a workbook are stacked `SHEET_ROW_STRIDE` rows apart.
    let row = row + (r1.min(r2) - 1) / SHEET_ROW_STRIDE * SHEET_ROW_STRIDE;
    let key = if c1 == c2 && r1 == r2 {
        (r1, c1)
    } else if c1 == c2 && (r1.min(r2)..=r1.max(r2)).contains(&row) {
        (row, c1)
    } else if r1 == r2 && (c1.min(c2)..=c1.max(c2)).contains(&col) {
        (r1, col)
    } else {
        return None;
    };
    Some(
        cells
            .get(&key)
            .map(|c| c.value.clone())
            .unwrap_or(Variant::Empty),
    )
}

pub fn evaluate(expr: &FormulaExpr, cells: &CellMap) -> Result<Variant, String> {
    // A function that fails because one of its arguments holds an error value
    // passes that value on, as Excel does.
    evaluate_expr(expr, cells).or_else(|message| match message.parse::<ExcelError>() {
        Ok(error) => Ok(Variant::Error(error)),
        Err(()) => Err(message),
    })
}

fn evaluate_expr(expr: &FormulaExpr, cells: &CellMap) -> Result<Variant, String> {
    if references_another_sheet(expr) {
        return Err("cross-sheet formula evaluation requires a workbook context".into());
    }
    match expr {
        FormulaExpr::Number(n) => Ok(as_integer_if_whole(*n)),
        FormulaExpr::Str(s) => Ok(Variant::Str(s.clone().into())),
        FormulaExpr::Bool(b) => Ok(Variant::Boolean(*b)),
        FormulaExpr::Omitted => Ok(Variant::Empty),
        FormulaExpr::CellRef { col, row, .. } => Ok(cells
            .get(&(*row, *col))
            .map(|c| c.value.clone())
            .unwrap_or(Variant::Empty)),
        FormulaExpr::Range { c1, r1, c2, r2, .. } => intersected_cell((*c1, *r1, *c2, *r2), cells)
            .ok_or_else(|| "Range cannot be used as a scalar value".into()),
        // `--(A1:A3)` negates every cell of the range, as in
        // `SUMPRODUCT(--(A1:A3))`.
        FormulaExpr::UnaryMinus(inner) => negate(operator_operand(inner, cells)?.0),
        FormulaExpr::BinOp { op, lhs, rhs } => eval_binop(op, lhs, rhs, cells),
        FormulaExpr::FuncCall { name, args } => {
            // Parser-internal encodings (see `parser::ARRAY_LITERAL_FN` and
            // `parser::ERROR_LITERALS`): no identifier starts with `#`/`{`.
            if name.starts_with('#') && args.is_empty() {
                return Ok(match name.parse::<ExcelError>() {
                    Ok(error) => Variant::Error(error),
                    Err(_) => Variant::Error(ExcelError::Name),
                });
            }
            if name == INDEX_RANGE_FN {
                let (c1, r1, c2, r2) = match index_range_bounds(args, cells) {
                    Ok(bounds) => bounds,
                    Err(error) => return Ok(Variant::Error(error)),
                };
                return Ok(Variant::Array(
                    collect_values(
                        &FormulaExpr::Range {
                            c1,
                            r1,
                            c2,
                            r2,
                            abs_c1: false,
                            abs_r1: false,
                            abs_c2: false,
                            abs_r2: false,
                            sheet: None,
                        },
                        cells,
                    )?
                    .into(),
                ));
            }
            if name == UNION_FN {
                return Ok(Variant::Array(collect_all(args, cells)?.into()));
            }
            if name == ARRAY_LITERAL_FN {
                return eval_array_literal(args, cells);
            }
            // 0-arg "call" is a name reference (LET / LAMBDA parameter)
            if args.is_empty()
                && let Some(v) = lookup_binding(name)
            {
                return Ok(v);
            }
            if implicit_intersection() && takes_arrays(name) {
                return with_implicit_intersection(false, || eval_func(name, args, cells));
            }
            match range_cache::shared_result(name, args, cells, || eval_func(name, args, cells)) {
                // A function's name with no parentheses, such as `=VLOOKUP`,
                // names nothing.
                Err(message) if args.is_empty() && message.contains(" requires ") => {
                    Ok(Variant::Error(ExcelError::Name))
                }
                result => result,
            }
        }
        FormulaExpr::Call { callee, args } => evaluate_lambda_call(callee, args, cells),
    }
}

/// Evaluates one cell's formula the way a worksheet does: if evaluation
/// fails (a type the operation can't use, an unsupported argument shape, a
/// size limit), that cell becomes `#VALUE!` -- one bad cell never aborts a
/// whole recalculation, as in Excel. Only cancellation still propagates.
pub(crate) fn evaluate_cell(expr: &FormulaExpr, cells: &CellMap) -> Result<Variant, String> {
    let result = match expr {
        FormulaExpr::BinOp {
            op: op @ (BinOpKind::Add | BinOpKind::Sub),
            lhs,
            rhs,
        } if !references_another_sheet(expr) => eval_final_sum(op, lhs, rhs, cells),
        FormulaExpr::FuncCall { name, args } if name == "SUM" => {
            evaluate(expr, cells).map(|value| snap_final_sum(value, args, cells))
        }
        _ => evaluate(expr, cells),
    };
    let result = match result {
        Ok(value) if implicit_intersection() => Ok(intersected_result(expr, value, cells)),
        result => result,
    };
    match result {
        // A formula never shows a blank: `=A1` on an empty A1 is 0 in Excel.
        Ok(Variant::Empty) => Ok(Variant::Integer(0)),
        // `=A1*Rate`, where `Rate` names one cell, computes over a range of
        // one cell: the formula's value is that number, not a list of one.
        Ok(Variant::Array(items)) if items.len() == 1 => Ok(items[0].clone()),
        Ok(value) => Ok(value),
        Err(message) if message.starts_with("CANCELED") => Err(message),
        Err(_) => Ok(Variant::Error(ExcelError::Value)),
    }
}

/// A `SUM` that is the whole formula and cancels to noise is 0, as in Excel.
fn snap_final_sum(value: Variant, args: &[FormulaExpr], cells: &CellMap) -> Variant {
    let Variant::Float(total) = value else {
        return value;
    };
    // Cheap test first: only a total this small can be noise worth collecting
    // the terms again for.
    if total == 0.0 || total.abs() > 1e-6 {
        return value;
    }
    let largest = args
        .iter()
        .filter_map(|arg| collect_values(arg, cells).ok())
        .flatten()
        .filter_map(|v| as_f64(&v))
        .fold(0.0_f64, |m, v| m.max(v.abs()));
    if total.abs() <= largest * (4.0 * f64::EPSILON) {
        Variant::Integer(0)
    } else {
        value
    }
}

// ── Function dispatch ─────────────────────────────────────────────────────────

fn eval_func(name: &str, args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    match name {
        "SUM" => func_sum(args, cells),
        "AVERAGE" => func_average(args, cells),
        "AVERAGEA" => func_averagea(args, cells),
        "MIN" => func_min(args, cells),
        "MINA" => func_mina(args, cells),
        "MAX" => func_max(args, cells),
        "MAXA" => func_maxa(args, cells),
        "COUNT" => func_count(args, cells),
        "COUNTA" => func_counta(args, cells),
        "IF" => func_if(args, cells),
        "AND" => func_and(args, cells),
        "OR" => func_or(args, cells),
        "NOT" => func_not(args, cells),
        "TRUE" => func_boolean_constant(args, true),
        "FALSE" => func_boolean_constant(args, false),
        "IFERROR" => func_iferror(args, cells),
        "IFNA" => func_ifna(args, cells),
        "LEFT" => func_left(args, cells),
        "RIGHT" => func_right(args, cells),
        "MID" => func_mid(args, cells),
        "LEN" => func_len(args, cells),
        "LEFTB" => func_leftb(args, cells),
        "RIGHTB" => func_rightb(args, cells),
        "MIDB" => func_midb(args, cells),
        "LENB" => func_lenb(args, cells),
        "ROUND" => func_round(args, cells),
        "ROUNDUP" => func_roundup(args, cells),
        "ROUNDDOWN" => func_rounddown(args, cells),
        "CONCATENATE" => func_concatenate(args, cells),
        "CONCAT" => func_concat(args, cells),
        "TEXT" => func_text(args, cells),
        "COUNTIF" => func_countif(args, cells),
        "SUMIF" => func_sumif(args, cells),
        "SUMIFS" => func_sumifs(args, cells),
        "COUNTIFS" => func_countifs(args, cells),
        "MEDIAN" => func_median(args, cells),
        "MODE.MULT" => func_mode_mult(args, cells, true),
        "MODE" | "MODE.SNGL" => func_mode_mult(args, cells, false),
        "FREQUENCY" => func_frequency(args, cells),
        "PROB" => func_prob(args, cells),
        "PRODUCT" => func_product(args, cells),
        "ROW" => func_row(args, cells),
        "ROWS" => func_rows(args, cells),
        "DATE" => func_date(args, cells),
        "TODAY" => func_today(args, cells),
        "NETWORKDAYS" => func_networkdays(args, cells),
        "WORKDAY" => func_workday(args, cells),
        "RANK" | "RANK.EQ" => func_rank(args, cells),
        "RANK.AVG" => func_rank_avg(args, cells),
        "IFS" => func_ifs(args, cells),
        "XLOOKUP" => func_xlookup(args, cells),
        "EOMONTH" => func_eomonth(args, cells),
        "SUBTOTAL" => func_subtotal(args, cells),
        "AGGREGATE" => func_aggregate(args, cells),
        // -- Numerical --
        "AVERAGEIF" => func_averageif(args, cells),
        "AVERAGEIFS" => func_averageifs(args, cells),
        "INT" => func_int(args, cells),
        "ISEVEN" => func_parity(args, cells, true),
        "ISODD" => func_parity(args, cells, false),
        "LARGE" => func_large(args, cells),
        "MAXIFS" => func_maxifs(args, cells),
        "MINIFS" => func_minifs(args, cells),
        "MOD" => func_mod(args, cells),
        "PERCENTILE" | "PERCENTILE.INC" => func_percentile(args, cells),
        "PERCENTILE.EXC" => func_percentile_exc(args, cells),
        "PERCENTOF" => func_percentof(args, cells),
        "PERCENTRANK" | "PERCENTRANK.INC" => func_percentrank(args, cells),
        "PERCENTRANK.EXC" => func_percentrank_exc(args, cells),
        "QUARTILE" | "QUARTILE.INC" => func_quartile(args, cells, false),
        "QUARTILE.EXC" => func_quartile(args, cells, true),
        "RAND" => func_rand(args, cells),
        "RANDBETWEEN" => func_randbetween(args, cells),
        "SMALL" => func_small(args, cells),
        "SUMPRODUCT" => func_sumproduct(args, cells),
        "SUMSQ" => func_sumsq(args, cells),
        "GEOMEAN" => func_geomean(args, cells),
        "HARMEAN" => func_harmean(args, cells),
        "DEVSQ" => func_devsq(args, cells),
        "AVEDEV" => func_avedev(args, cells),
        "TRIMMEAN" => func_trimmean(args, cells),
        "SKEW" => func_skew(args, cells),
        "SKEW.P" => func_skew_p(args, cells),
        "KURT" => func_kurt(args, cells),
        "PHI" => func_phi(args, cells),
        "GAUSS" => func_gauss(args, cells),
        "TRUNC" => func_trunc(args, cells),
        // -- String --
        "ASC" => func_asc(args, cells),
        "CHAR" => func_char(args, cells),
        "CODE" => func_code(args, cells),
        "EXACT" => func_exact(args, cells),
        "FIND" => func_find(args, cells),
        "JIS" | "DBCS" => func_jis(args, cells),
        "LOWER" => func_lower(args, cells),
        "PHONETIC" => func_phonetic(args, cells),
        "PROPER" => func_proper(args, cells),
        "REPLACE" => func_replace(args, cells),
        "REPLACEB" => func_replaceb(args, cells),
        "SEARCH" => func_search(args, cells),
        "SEARCHB" => func_searchb(args, cells),
        "FINDB" => func_findb(args, cells),
        "SUBSTITUTE" => func_substitute(args, cells),
        "TEXTJOIN" => func_textjoin(args, cells),
        "TEXTSPLIT" => func_textsplit(args, cells),
        "TEXTBEFORE" => func_textbefore(args, cells),
        "TEXTAFTER" => func_textafter(args, cells),
        "ENCODEURL" => func_encodeurl(args, cells),
        "VALUETOTEXT" => func_valuetotext(args, cells),
        "ARRAYTOTEXT" => func_arraytotext(args, cells),
        "HYPERLINK" => func_hyperlink(args, cells),
        "TRIM" => func_trim(args, cells),
        "CLEAN" => func_clean(args, cells),
        "T" => func_t(args, cells),
        "FIXED" => func_fixed(args, cells),
        "DOLLAR" | "USDOLLAR" => func_dollar(args, cells),
        "BAHTTEXT" => func_bahttext(args, cells),
        "BASE" => func_base(args, cells),
        "DECIMAL" => func_decimal(args, cells),
        "UNICHAR" => func_unichar(args, cells),
        "UNICODE" => func_unicode(args, cells),
        "UPPER" => func_upper(args, cells),
        "VALUE" => func_value(args, cells),
        "REPT" => func_rept(args, cells),
        "NUMBERVALUE" => func_numbervalue(args, cells),
        "REGEXTEST" => func_regextest(args, cells),
        "REGEXEXTRACT" => func_regexextract(args, cells),
        "REGEXREPLACE" => func_regexreplace(args, cells),
        "DETECTLANGUAGE" => func_detectlanguage(args, cells),
        // -- Date/Time --
        "YEAR" => func_year(args, cells),
        "MONTH" => func_month(args, cells),
        "DAY" => func_day(args, cells),
        "WEEKDAY" => func_weekday(args, cells),
        "WEEKNUM" => func_weeknum(args, cells),
        "ISOWEEKNUM" => func_isoweeknum(args, cells),
        "DAYS" => func_days(args, cells),
        "DAYS360" => func_days360(args, cells),
        "YEARFRAC" => func_yearfrac(args, cells),
        "EDATE" => func_edate(args, cells),
        "DATEDIF" => func_datedif(args, cells),
        "DATEVALUE" => func_datevalue(args, cells),
        "NOW" => func_now(args, cells),
        "TIME" => func_time_fn(args, cells),
        "TIMEVALUE" => func_timevalue(args, cells),
        "HOUR" => func_hour(args, cells),
        "MINUTE" => func_minute(args, cells),
        "SECOND" => func_second(args, cells),
        "NETWORKDAYS.INTL" => func_networkdays_intl(args, cells),
        "WORKDAY.INTL" => func_workday_intl(args, cells),
        // -- Logic --
        "SWITCH" => func_switch(args, cells),
        "XOR" => func_xor(args, cells),
        // -- Lookup --
        "CHOOSE" => func_choose(args, cells),
        "COLUMN" => func_column(args, cells),
        "COLUMNS" => func_columns(args, cells),
        "LOOKUP" => func_lookup(args, cells),
        "XMATCH" => func_xmatch(args, cells),
        // -- Info --
        "ISBLANK" => func_isblank(args, cells),
        "ISFORMULA" => func_isformula(args, cells),
        "ISOMITTED" => func_isomitted(args, cells),
        "SHEET" => func_sheet(args, cells),
        "SHEETS" => func_sheets(args, cells),
        "ISREF" => func_isref(args, cells),
        "ISERROR" => func_iserror(args, cells),
        "ISERR" => func_iserr(args, cells),
        "ISNA" => func_isna(args, cells),
        "ISNUMBER" => func_isnumber(args, cells),
        "ISTEXT" => func_istext(args, cells),
        "ISLOGICAL" => func_islogical(args, cells),
        "ISNONTEXT" => func_isnontext(args, cells),
        "N" => func_n(args, cells),
        "NA" => func_na(args, cells),
        "TYPE" => func_type_fn(args, cells),
        "ERROR.TYPE" => func_error_type(args, cells),
        "FORMULATEXT" => func_formulatext(args, cells),
        "CELL" => func_cell(args, cells),
        "AREAS" => func_areas(args, cells),
        "INFO" => func_info(args, cells),
        "VLOOKUP" => func_vlookup(args, cells),
        "HLOOKUP" => func_hlookup(args, cells),
        "INDEX" => func_index(args, cells),
        "MATCH" => func_match_fn(args, cells),
        "GETPIVOTDATA" => func_getpivotdata(args, cells),
        // ── Statistics ───────────────────────────────────────────────────────
        "STDEV" | "STDEV.S" => func_stdev_s(args, cells),
        "STDEVA" => func_stdev_a(args, cells),
        "STDEVP" | "STDEV.P" => func_stdev_p(args, cells),
        "STDEVPA" => func_stdev_pa(args, cells),
        "VAR" | "VAR.S" => func_var_s(args, cells),
        "VARA" => func_var_a(args, cells),
        "VARP" | "VAR.P" => func_var_p(args, cells),
        "VARPA" => func_var_pa(args, cells),
        "CORREL" | "PEARSON" => func_correl(args, cells),
        "SLOPE" => func_slope(args, cells),
        "INTERCEPT" => func_intercept(args, cells),
        "RSQ" => func_rsq(args, cells),
        "FORECAST.LINEAR" | "FORECAST" => func_forecast_linear(args, cells),
        "FORECAST.ETS" => func_forecast_ets(args, cells),
        "FORECAST.ETS.SEASONALITY" => func_forecast_ets_seasonality(args, cells),
        "FORECAST.ETS.CONFINT" => func_forecast_ets_confint(args, cells),
        "FORECAST.ETS.STAT" => func_forecast_ets_stat(args, cells),
        "TREND" => func_trend(args, cells),
        "GROWTH" => func_growth(args, cells),
        "LINEST" => func_linest(args, cells),
        "LOGEST" => func_logest(args, cells),
        "STEYX" => func_steyx(args, cells),
        "FISHER" => func_fisher(args, cells),
        "FISHERINV" => func_fisherinv(args, cells),
        "STANDARDIZE" => func_standardize(args, cells),
        "Z.TEST" | "ZTEST" => func_z_test(args, cells),
        "CONFIDENCE.NORM" | "CONFIDENCE" => func_confidence_norm(args, cells),
        "CONFIDENCE.T" => func_confidence_t(args, cells),
        "COVARIANCE.S" => func_covariance_s(args, cells),
        "COVARIANCE.P" | "COVAR" => func_covariance_p(args, cells),
        "FTEST" | "F.TEST" => func_ftest(args, cells),
        "CHITEST" | "CHISQ.TEST" => func_chitest(args, cells),
        "NORM.DIST" | "NORMDIST" => func_norm_dist(args, cells),
        "NORM.INV" | "NORMINV" => func_norm_inv(args, cells),
        "NORM.S.DIST" => func_norm_s_dist(args, cells, false),
        "NORMSDIST" => func_norm_s_dist(args, cells, true),
        "NORM.S.INV" | "NORMSINV" => func_norm_s_inv(args, cells),
        "BINOM.DIST" | "BINOMDIST" => func_binom_dist(args, cells),
        "BINOM.DIST.RANGE" => func_binom_dist_range(args, cells),
        "BINOM.INV" | "CRITBINOM" => func_binom_inv(args, cells),
        "NEGBINOM.DIST" | "NEGBINOMDIST" => func_negbinom_dist(args, cells),
        "HYPGEOM.DIST" | "HYPGEOMDIST" => func_hypgeom_dist(args, cells),
        "POISSON.DIST" | "POISSON" => func_poisson_dist(args, cells),
        "GAMMA" => func_gamma(args, cells),
        "GAMMALN" | "GAMMALN.PRECISE" => func_gammaln(args, cells),
        "GAMMA.DIST" | "GAMMADIST" => func_gamma_dist(args, cells),
        "GAMMA.INV" | "GAMMAINV" => func_gamma_inv(args, cells),
        "BETA.DIST" => func_beta_dist(args, cells, false),
        "BETADIST" => func_beta_dist(args, cells, true),
        "BETA.INV" | "BETAINV" => func_beta_inv(args, cells),
        "CHISQ.DIST" => func_chisq_dist(args, cells),
        "CHISQ.DIST.RT" | "CHIDIST" => func_chisq_dist_rt(args, cells),
        "CHISQ.INV" => func_chisq_inv(args, cells),
        "CHISQ.INV.RT" | "CHIINV" => func_chisq_inv_rt(args, cells),
        "F.DIST" => func_f_dist(args, cells),
        "F.DIST.RT" | "FDIST" => func_f_dist_rt(args, cells),
        "F.DIST.2T" => func_f_dist_2t(args, cells),
        "F.INV" => func_f_inv(args, cells),
        "F.INV.RT" | "FINV" => func_f_inv_rt(args, cells),
        "WEIBULL.DIST" | "WEIBULL" => func_weibull_dist(args, cells),
        "EXPON.DIST" | "EXPONDIST" => func_expon_dist(args, cells),
        "LOGNORM.DIST" | "LOGNORMDIST" => func_lognorm_dist(args, cells),
        "LOGNORM.INV" | "LOGINV" => func_lognorm_inv(args, cells),
        "T.DIST" => func_t_dist(args, cells),
        "T.DIST.2T" => func_t_dist_2t(args, cells),
        "T.DIST.RT" => func_t_dist_rt(args, cells),
        "T.INV" => func_t_inv(args, cells),
        "T.INV.2T" => func_t_inv_2t(args, cells),
        "TDIST" => func_tdist_legacy(args, cells),
        "TINV" => func_t_inv_2t(args, cells),
        "TTEST" | "T.TEST" => func_ttest(args, cells),
        // ── Rounding ─────────────────────────────────────────────────────────
        "FLOOR" => func_floor(args, cells),
        "FLOOR.MATH" => func_round_math(args, cells, false),
        "CEILING" => func_ceiling(args, cells),
        "CEILING.MATH" => func_round_math(args, cells, true),
        "FLOOR.PRECISE" | "ISO.FLOOR" => func_precise_round(args, cells, false),
        "CEILING.PRECISE" | "ISO.CEILING" | "ECMA.CEILING" => func_precise_round(args, cells, true),
        "EVEN" => func_even_odd(args, cells, true),
        "ODD" => func_even_odd(args, cells, false),
        "MROUND" => func_mround(args, cells),
        // ── Math ─────────────────────────────────────────────────────────────
        "ABS" => func_abs(args, cells),
        "SQRT" => func_sqrt(args, cells),
        "SQRTPI" => func_sqrtpi(args, cells),
        "POWER" => func_power(args, cells),
        "EXP" => func_exp(args, cells),
        "LOG" => func_log(args, cells),
        "LOG10" => func_log10(args, cells),
        "LN" => func_ln(args, cells),
        // ── Engineering ─────────────────────────────────────────────────────
        "BITAND" => func_bitwise(args, cells, "BITAND"),
        "BITOR" => func_bitwise(args, cells, "BITOR"),
        "BITXOR" => func_bitwise(args, cells, "BITXOR"),
        "BITLSHIFT" => func_bitshift(args, cells, true),
        "BITRSHIFT" => func_bitshift(args, cells, false),
        "DELTA" => func_delta(args, cells),
        "GESTEP" => func_gestep(args, cells),
        "ERF" | "ERF.PRECISE" => func_erf(args, cells),
        "ERFC" | "ERFC.PRECISE" => func_erfc(args, cells),
        "BESSELJ" => bessel::evaluate_bessel(args, cells, bessel::BesselKind::J),
        "BESSELI" => bessel::evaluate_bessel(args, cells, bessel::BesselKind::I),
        "BESSELY" => bessel::evaluate_bessel(args, cells, bessel::BesselKind::Y),
        "BESSELK" => bessel::evaluate_bessel(args, cells, bessel::BesselKind::K),
        "DEC2BIN" => func_dec_to_radix(args, cells, 2),
        "DEC2HEX" => func_dec_to_radix(args, cells, 16),
        "DEC2OCT" => func_dec_to_radix(args, cells, 8),
        "BIN2DEC" => func_radix_to_dec(args, cells, 2),
        "HEX2DEC" => func_radix_to_dec(args, cells, 16),
        "OCT2DEC" => func_radix_to_dec(args, cells, 8),
        "BIN2HEX" => func_radix_to_radix(args, cells, 2, 16),
        "BIN2OCT" => func_radix_to_radix(args, cells, 2, 8),
        "HEX2BIN" => func_radix_to_radix(args, cells, 16, 2),
        "HEX2OCT" => func_radix_to_radix(args, cells, 16, 8),
        "OCT2BIN" => func_radix_to_radix(args, cells, 8, 2),
        "OCT2HEX" => func_radix_to_radix(args, cells, 8, 16),
        "CONVERT" => func_convert(args, cells),
        "ROMAN" => func_roman(args, cells),
        "ARABIC" => func_arabic(args, cells),
        "COMPLEX" => func_complex(args, cells),
        "IMREAL" => func_imreal(args, cells),
        "IMAGINARY" => func_imaginary(args, cells),
        "IMARGUMENT" => func_imargument(args, cells),
        "IMABS" => func_imabs(args, cells),
        "IMSUM" => func_imsum(args, cells),
        "IMSUB" => func_imsub(args, cells),
        "IMPRODUCT" => func_improduct(args, cells),
        "IMDIV" => func_imdiv(args, cells),
        "IMCONJUGATE" => func_imconjugate(args, cells),
        "IMEXP" => func_imexp(args, cells),
        "IMLN" => func_imln(args, cells),
        "IMLOG10" => func_imlog10(args, cells),
        "IMLOG2" => func_imlog2(args, cells),
        "IMSQRT" => func_imsqrt(args, cells),
        "IMPOWER" => func_impower(args, cells),
        "IMSIN" => func_imsin(args, cells),
        "IMCOS" => func_imcos(args, cells),
        "IMTAN" => func_imtan(args, cells),
        "IMSINH" => func_imsinh(args, cells),
        "IMCOSH" => func_imcosh(args, cells),
        "IMTANH" => func_imtanh(args, cells),
        "IMSEC" => func_imsec(args, cells),
        "IMCSC" => func_imcsc(args, cells),
        "IMCOT" => func_imcot(args, cells),
        "IMASIN" => func_imasin(args, cells),
        "IMACOS" => func_imacos(args, cells),
        "IMATAN" => func_imatan(args, cells),
        "IMACOT" => func_imacot(args, cells),
        "IMASINH" => func_imasinh(args, cells),
        "IMACOSH" => func_imacosh(args, cells),
        "IMATANH" => func_imatanh(args, cells),
        "IMSECH" => func_imsech(args, cells),
        "IMCSCH" => func_imcsch(args, cells),
        "IMCOTH" => func_imcoth(args, cells),
        // ── Trigonometry ──────────────────────────────────────────────────────
        "PI" => func_pi(args, cells),
        "SIN" => func_periodic(args, cells, f64::sin),
        "COS" => func_periodic(args, cells, f64::cos),
        "TAN" => func_periodic(args, cells, f64::tan),
        "ASIN" => func_trig1(args, cells, f64::asin),
        "ACOS" => func_trig1(args, cells, f64::acos),
        "ATAN" => func_trig1(args, cells, f64::atan),
        "ATAN2" => func_atan2(args, cells),
        "DEGREES" => func_trig1(args, cells, f64::to_degrees),
        "RADIANS" => func_trig1(args, cells, f64::to_radians),
        "SINH" | "COSH" | "TANH" | "ASINH" | "ACOSH" | "ATANH" | "SEC" | "SECH" | "CSC"
        | "CSCH" | "COT" | "COTH" | "ACOT" | "ACOTH" => func_extended_trig(args, cells, name),
        // ── Info ─────────────────────────────────────────────────────────────
        "COUNTBLANK" => func_countblank(args, cells),
        "ADDRESS" => func_address(args, cells),
        "INDIRECT" => func_indirect(args, cells),
        "OFFSET" => func_offset(args, cells),
        // ── Array / spill functions ───────────────────────────────────────────
        "FILTER" => func_filter(args, cells),
        "FILTERXML" => func_filterxml(args, cells),
        "GROUPBY" => func_groupby(args, cells),
        "PIVOTBY" => func_pivotby(args, cells),
        "UNIQUE" => func_unique(args, cells),
        "SORT" => func_sort(args, cells),
        "SORTBY" => func_sortby(args, cells),
        "SEQUENCE" => func_sequence(args, cells),
        "TRANSPOSE" => func_transpose(args, cells),
        "MUNIT" => func_munit(args, cells),
        "MMULT" => func_mmult(args, cells),
        "MDETERM" => func_mdeterm(args, cells),
        "MINVERSE" => func_minverse(args, cells),
        "TOCOL" => func_tocol(args, cells),
        "TOROW" => func_torow(args, cells),
        "WRAPCOLS" => func_wrapcols(args, cells),
        "WRAPROWS" => func_wraprows(args, cells),
        "RANDARRAY" => func_randarray(args, cells),
        "TAKE" => func_take(args, cells),
        "DROP" => func_drop(args, cells),
        "VSTACK" => func_vstack(args, cells),
        "HSTACK" => func_hstack(args, cells),
        "CHOOSECOLS" => func_choosecols(args, cells),
        "CHOOSEROWS" => func_chooserows(args, cells),
        "EXPAND" => func_expand(args, cells),
        "TRIMRANGE" => func_trimrange(args, cells),
        "SINGLE" => func_single(args, cells),
        "ANCHORARRAY" => func_anchorarray(args, cells),
        "MAKEARRAY" => func_makearray(args, cells),
        // ── Math / Financial ─────────────────────────────────────────────────
        "COMBIN" => func_combin(args, cells),
        "COMBINA" => func_combina(args, cells),
        "FACT" => func_fact(args, cells),
        "FACTDOUBLE" => func_factdouble(args, cells),
        "PERMUT" => func_permut(args, cells),
        "PERMUTATIONA" => func_permutationa(args, cells),
        "MULTINOMIAL" => func_multinomial(args, cells),
        "GCD" => func_gcd(args, cells),
        "LCM" => func_lcm(args, cells),
        "QUOTIENT" => func_quotient(args, cells),
        "SIGN" => func_sign(args, cells),
        "SUMX2MY2" => func_sumx2my2(args, cells),
        "SUMX2PY2" => func_sumx2py2(args, cells),
        "SUMXMY2" => func_sumxmy2(args, cells),
        "SERIESSUM" => func_seriessum(args, cells),
        "PMT" => func_pmt(args, cells),
        "FV" => func_fv(args, cells),
        "PV" => func_pv(args, cells),
        "NPER" => func_nper(args, cells),
        "RATE" => func_rate(args, cells),
        "IPMT" => func_ipmt(args, cells),
        "PPMT" => func_ppmt(args, cells),
        "ISPMT" => func_ispmt(args, cells),
        "NPV" => func_npv(args, cells),
        "IRR" => func_irr(args, cells),
        "MIRR" => func_mirr(args, cells),
        "XNPV" => func_xnpv(args, cells),
        "XIRR" => func_xirr(args, cells),
        "SLN" => func_sln(args, cells),
        "SYD" => func_syd(args, cells),
        "DB" => func_db(args, cells),
        "DDB" => func_ddb(args, cells),
        "VDB" => func_vdb(args, cells),
        "AMORLINC" => func_amorlinc(args, cells),
        "AMORDEGRC" => func_amordegrc(args, cells),
        "EFFECT" => func_effect(args, cells),
        "NOMINAL" => func_nominal(args, cells),
        "RRI" => func_rri(args, cells),
        "CUMIPMT" => func_cumipmt(args, cells),
        "CUMPRINC" => func_cumprinc(args, cells),
        "FVSCHEDULE" => func_fvschedule(args, cells),
        "DOLLARDE" => func_dollarde(args, cells),
        "DOLLARFR" => func_dollarfr(args, cells),
        "EUROCONVERT" => func_euroconvert(args, cells),
        "PDURATION" => func_pduration(args, cells),
        "PRICEDISC" => func_pricedisc(args, cells),
        "DISC" => func_disc(args, cells),
        "RECEIVED" => func_received(args, cells),
        "YIELDDISC" => func_yielddisc(args, cells),
        "ACCRINTM" => func_accrintm(args, cells),
        "ACCRINT" => func_accrint(args, cells),
        "COUPDAYBS" => func_coupdaybs(args, cells),
        "COUPDAYS" => func_coupdays(args, cells),
        "COUPDAYSNC" => func_coupdaysnc(args, cells),
        "COUPNCD" => func_coupncd(args, cells),
        "COUPNUM" => func_coupnum(args, cells),
        "COUPPCD" => func_couppcd(args, cells),
        "INTRATE" => func_intrate(args, cells),
        "PRICEMAT" => func_pricemat(args, cells),
        "YIELDMAT" => func_yieldmat(args, cells),
        "DURATION" => func_duration(args, cells, false),
        "MDURATION" => func_duration(args, cells, true),
        "PRICE" => func_price(args, cells),
        "YIELD" => func_yield(args, cells),
        "ODDFPRICE" => func_oddfprice(args, cells),
        "ODDFYIELD" => func_oddfyield(args, cells),
        "ODDLPRICE" => func_oddlprice(args, cells),
        "ODDLYIELD" => func_oddlyield(args, cells),
        "TBILLPRICE" => func_tbillprice(args, cells),
        "TBILLYIELD" => func_tbillyield(args, cells),
        "TBILLEQ" => func_tbilleq(args, cells),
        // ── Database ─────────────────────────────────────────────────────────
        "DGET" => func_dget(args, cells),
        "DSUM" => func_dsum(args, cells),
        "DAVERAGE" => func_daverage(args, cells),
        "DCOUNT" => func_dcount(args, cells),
        "DCOUNTA" => func_dcounta(args, cells),
        "DMAX" => func_dmax(args, cells),
        "DMIN" => func_dmin(args, cells),
        "DPRODUCT" => func_dproduct(args, cells),
        "DSTDEV" => func_dstdev(args, cells),
        "DSTDEVP" => func_dstdevp(args, cells),
        "DVAR" => func_dvar(args, cells),
        "DVARP" => func_dvarp(args, cells),
        // ── LET / higher-order ───────────────────────────────────────────────
        "LET" => func_let(args, cells),
        "LAMBDA" => func_lambda(args, cells),
        "MAP" => func_map(args, cells),
        "REDUCE" => func_reduce(args, cells),
        "SCAN" => func_scan(args, cells),
        "BYROW" => func_byrow(args, cells),
        "BYCOL" => func_bycol(args, cells),
        // These worksheet names require code loading, a remote service, or a
        // live cube/data connection. Recognize them explicitly but fail
        // closed without evaluating arguments or performing external I/O.
        "CALL" | "CUBEKPIMEMBER" | "CUBEMEMBER" | "CUBEMEMBERPROPERTY" | "CUBERANKEDMEMBER"
        | "CUBESET" | "CUBESETCOUNT" | "CUBEVALUE" | "IMAGE" | "REGISTER.ID" | "RTD"
        | "STOCKHISTORY" | "WEBSERVICE" => func_external_boundary(name),
        "TRANSLATE" => func_translate(args, cells),
        _ => Ok(Variant::Error(ExcelError::Name)),
    }
}

fn func_external_boundary(name: &str) -> Result<Variant, String> {
    let _ = name;
    Ok(Variant::Error(ExcelError::NA))
}

fn func_translate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let source = to_str(&evaluate(&args[1], cells)?);
    let target = to_str(&evaluate(&args[2], cells)?);
    let normalize_language = |language: &str| language.trim().to_ascii_lowercase();
    if !source.trim().is_empty()
        && !target.trim().is_empty()
        && normalize_language(&source) == normalize_language(&target)
    {
        return Ok(Variant::Str(text.into()));
    }
    // Actual translation requires Microsoft's remote service. Keep the
    // offline runtime deterministic and fail closed for non-identity pairs.
    Ok(Variant::Error(ExcelError::NA))
}

// ── Arithmetic ────────────────────────────────────────────────────────────────

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod regression_tests;
#[cfg(test)]
mod sweep_tests;
#[cfg(test)]
mod value_tests;

#[cfg(test)]
mod tests;
