//! Sorting cells in place: `Range.Sort` (up to three keys, `Header`,
//! `MatchCase`, `Orientation`, `DataOption`) and the `Worksheet.Sort` /
//! `ListObject.Sort` object with its `SortFields` collection — the form the
//! macro recorder writes:
//!
//! ```vba
//! With ActiveWorkbook.Worksheets("Sheet1").Sort
//!     .SortFields.Clear
//!     .SortFields.Add2 Key:=Range("B2:B10"), Order:=xlDescending
//!     .SetRange Range("A1:C10")
//!     .Header = xlYes
//!     .Apply
//! End With
//! ```
//!
//! Order follows Excel: numbers (and dates) before text before logicals
//! before errors; text compares without case unless `MatchCase` is set
//! (then lower case sorts first); blank cells go last in both directions;
//! equal keys keep their original order. Formulas move with their rows,
//! their relative references adjusted as Excel does. Direct cell formatting
//! moves with its cell.

use super::*;

/// `Worksheet.Sort`, `ListObject.Sort`, their `SortFields`, or one field.
#[derive(Debug, Clone, PartialEq)]
pub struct SortRef {
    /// Lowercase sheet key.
    pub sheet: String,
    /// The table's internal name for `ListObject.Sort`.
    pub table: Option<String>,
    pub kind: SortKind,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum SortKind {
    Sort,
    SortFields,
    /// The 0-based position of a field in `SortFields`.
    SortField(usize),
}

pub(super) fn sort_type_name(sort: &SortRef) -> &'static str {
    match sort.kind {
        SortKind::Sort => "Sort",
        SortKind::SortFields => "SortFields",
        SortKind::SortField(_) => "SortField",
    }
}

/// The settings a `Sort` object keeps between statements.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct SortState {
    fields: Vec<SortFieldSpec>,
    range: Option<RangeRef>,
    /// xlGuess 0, xlYes 1, xlNo 2.
    header: i64,
    match_case: bool,
    /// xlTopToBottom 1, xlLeftToRight 2.
    orientation: i64,
    /// xlPinYin 1, xlStroke 2 — kept for reads; it changes nothing here.
    sort_method: i64,
}

impl Default for SortState {
    fn default() -> Self {
        SortState {
            fields: Vec::new(),
            range: None,
            header: XL_NO,
            match_case: false,
            orientation: XL_TOP_TO_BOTTOM,
            sort_method: 1,
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
struct SortFieldSpec {
    key: RangeRef,
    descending: bool,
    text_as_number: bool,
    custom_order: Option<Vec<String>>,
}

/// One sort key, resolved against the block being sorted.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct SortKey {
    /// The key's absolute column (top-to-bottom sort) or row (left-to-right).
    pub index: u32,
    pub descending: bool,
    /// `DataOption:=xlSortTextAsNumbers`: text that reads as a number sorts
    /// with the numbers.
    pub text_as_number: bool,
    /// `CustomOrder:="High,Medium,Low"`: listed values first, in list order.
    pub custom_order: Option<Vec<String>>,
}

const XL_YES: i64 = 1;
const XL_NO: i64 = 2;
const XL_GUESS: i64 = 0;
const XL_TOP_TO_BOTTOM: i64 = 1;
const XL_LEFT_TO_RIGHT: i64 = 2;
const XL_DESCENDING: i64 = 2;
const XL_SORT_TEXT_AS_NUMBERS: i64 = 1;

/// `Range.Sort`'s parameters, in order.
const RANGE_SORT_PARAMS: &[&str] = &[
    "key1",
    "order1",
    "key2",
    "type",
    "order2",
    "key3",
    "order3",
    "header",
    "ordercustom",
    "matchcase",
    "orientation",
    "sortmethod",
    "dataoption1",
    "dataoption2",
    "dataoption3",
];

/// `SortFields.Add` / `SortFields.Add2`'s parameters, in order.
const SORT_FIELDS_ADD_PARAMS: &[&str] = &[
    "key",
    "sorton",
    "order",
    "customorder",
    "dataoption",
    "subfield",
];

/// Puts each argument in its parameter's slot; `None` is an omitted one.
fn bind_args<'a>(
    args: &'a [Expr],
    names: &[&str],
    what: &str,
) -> Result<Vec<Option<&'a Expr>>, String> {
    let mut out = vec![None; names.len()];
    let mut position = 0;
    for arg in args {
        match arg {
            Expr::NamedArg { name, value } => {
                let index = names
                    .iter()
                    .position(|candidate| candidate == name)
                    .ok_or_else(|| format!("{}: unknown argument '{}'", what, name))?;
                out[index] = Some(value.as_ref());
            }
            Expr::OmittedArg => position += 1,
            other => {
                if position >= names.len() {
                    return Err(format!("{}: too many arguments", what));
                }
                out[position] = Some(other);
                position += 1;
            }
        }
    }
    Ok(out)
}

fn as_int(value: &Variant, what: &str) -> Result<i64, String> {
    Ok(to_f64(value)
        .map_err(|_| format!("{}: expected a number", what))?
        .round() as i64)
}

/// Excel's sort classes: numbers, text, logicals, errors. Blanks are
/// handled separately because they go last in both directions.
fn sort_class(value: &Variant, text_as_number: bool) -> (u8, Option<f64>) {
    match value {
        Variant::Integer(n) | Variant::Date(n) => (0, Some(*n as f64)),
        Variant::Float(f) => (0, Some(*f)),
        Variant::Str(s) if text_as_number => match s.trim().parse::<f64>() {
            Ok(f) if !s.trim().is_empty() => (0, Some(f)),
            _ => (1, None),
        },
        Variant::Boolean(_) => (2, None),
        Variant::Error(_) => (3, None),
        _ => (1, None),
    }
}

fn is_blank(value: &Variant) -> bool {
    matches!(value, Variant::Empty | Variant::Null)
}

/// Text order: case-insensitive; with `match_case`, a tie is broken with
/// lower case first (`a` < `A`), as Excel does.
fn compare_text(a: &str, b: &str, match_case: bool) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    // A sort does this thousands of times over, so ASCII text is folded as it
    // is compared; anything else takes the full lower-casing.
    let folded = if a.is_ascii() && b.is_ascii() {
        let shared = a.len().min(b.len());
        a.as_bytes()[..shared]
            .iter()
            .zip(&b.as_bytes()[..shared])
            .map(|(x, y)| x.to_ascii_lowercase().cmp(&y.to_ascii_lowercase()))
            .find(|&order| order != Equal)
            .unwrap_or_else(|| a.len().cmp(&b.len()))
    } else {
        a.to_lowercase().cmp(&b.to_lowercase())
    };
    if folded != Equal || !match_case {
        return folded;
    }
    for (x, y) in a.chars().zip(b.chars()) {
        if x == y {
            continue;
        }
        return match (x.is_lowercase(), y.is_lowercase()) {
            (true, false) => Less,
            (false, true) => Greater,
            _ => x.cmp(&y),
        };
    }
    a.chars().count().cmp(&b.chars().count())
}

/// The text `value` sorts as, borrowed when it already is text.
fn sort_text(value: &Variant) -> std::borrow::Cow<'_, str> {
    match value {
        Variant::Str(s) => std::borrow::Cow::Borrowed(s),
        other => vba_to_str(other).into(),
    }
}

/// Ascending order of two non-blank values under one key.
fn compare_values(a: &Variant, b: &Variant, key: &SortKey, match_case: bool) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    if let Some(list) = &key.custom_order {
        let rank = |v: &Variant| {
            let text = vba_to_str(v);
            list.iter()
                .position(|item| item.eq_ignore_ascii_case(&text) || *item == text)
        };
        match (rank(a), rank(b)) {
            (Some(x), Some(y)) => return x.cmp(&y),
            (Some(_), None) => return Less,
            (None, Some(_)) => return Greater,
            (None, None) => {}
        }
    }
    let (class_a, num_a) = sort_class(a, key.text_as_number);
    let (class_b, num_b) = sort_class(b, key.text_as_number);
    if class_a != class_b {
        return class_a.cmp(&class_b);
    }
    match (num_a, num_b) {
        (Some(x), Some(y)) => x.partial_cmp(&y).unwrap_or(Equal),
        _ => match (a, b) {
            (Variant::Boolean(x), Variant::Boolean(y)) => x.cmp(y),
            (Variant::Error(_), Variant::Error(_)) => Equal,
            _ => compare_text(&sort_text(a), &sort_text(b), match_case),
        },
    }
}

/// Order of two lines (rows or columns) of the block under every key.
fn compare_lines(
    a: &[Variant],
    b: &[Variant],
    keys: &[(usize, &SortKey)],
    match_case: bool,
) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    for (offset, key) in keys {
        let va = a.get(*offset).unwrap_or(&Variant::Empty);
        let vb = b.get(*offset).unwrap_or(&Variant::Empty);
        let ord = match (is_blank(va), is_blank(vb)) {
            (true, true) => Equal,
            (true, false) => Greater,
            (false, true) => Less,
            (false, false) => {
                let ord = compare_values(va, vb, key, match_case);
                if key.descending { ord.reverse() } else { ord }
            }
        };
        if ord != Equal {
            return ord;
        }
    }
    Equal
}

/// `Header:=xlGuess`: the first line is a header when its key value is text
/// and the next line's is not, or when the whole first line is text above a
/// line holding any number, date or logical.
fn guess_header(lines: &[Vec<Variant>], offsets: &[usize]) -> bool {
    let (Some(first), Some(second)) = (lines.first(), lines.get(1)) else {
        return false;
    };
    let is_text = |v: &Variant| matches!(v, Variant::Str(_));
    let is_data = |v: &Variant| !is_blank(v) && !is_text(v);
    if let Some(&offset) = offsets.first()
        && first.get(offset).is_some_and(is_text)
        && second.get(offset).is_some_and(is_data)
    {
        return true;
    }
    first.iter().all(|v| is_text(v) || is_blank(v))
        && first.iter().any(is_text)
        && second.iter().any(is_data)
}

fn transpose(grid: Vec<Vec<Variant>>) -> Vec<Vec<Variant>> {
    let width = grid.iter().map(Vec::len).max().unwrap_or(0);
    let mut out = vec![Vec::with_capacity(grid.len()); width];
    for row in grid {
        for (col, value) in row.into_iter().enumerate() {
            out[col].push(value);
        }
    }
    out
}

/// The new line offset for each source line in a sort, including the header.
#[derive(Clone)]
pub(super) struct SortPermutation {
    rect: Rect,
    left_to_right: bool,
    destination: Vec<u32>,
}

impl SortPermutation {
    fn position(&self, (row, col): (u32, u32)) -> (u32, u32) {
        if !rect_has_cell(self.rect, row, col) {
            return (row, col);
        }
        if self.left_to_right {
            let base = self.rect.start_col;
            (row, base + self.destination[(col - base) as usize])
        } else {
            let base = self.rect.start_row;
            (base + self.destination[(row - base) as usize], col)
        }
    }

    pub(super) fn inverse(&self) -> Self {
        let mut destination = vec![0; self.destination.len()];
        for (from, &to) in self.destination.iter().enumerate() {
            destination[to as usize] = from as u32;
        }
        Self {
            destination,
            ..self.clone()
        }
    }

    fn move_keys<T>(&self, map: Option<&mut HashMap<(u32, u32), T>>) {
        if let Some(map) = map {
            // Remove all moved entries first, including those whose destination
            // is occupied by another entry in the same permutation.
            let moved: Vec<_> = map
                .extract_if(|&(row, col), _| rect_has_cell(self.rect, row, col))
                .collect();
            map.extend(
                moved
                    .into_iter()
                    .map(|(pos, value)| (self.position(pos), value)),
            );
        }
    }
}

impl Vm {
    pub(super) fn permute_sort_styles(&mut self, sheet: &str, order: &SortPermutation) {
        order.move_keys(self.0.xl.cell_style_indices.get_mut(sheet));
        order.move_keys(self.0.xl.cell_number_formats.get_mut(sheet));
        order.move_keys(self.0.xl.pending_number_formats.get_mut(sheet));
        order.move_keys(self.0.xl.pending_style_attrs.get_mut(sheet));
        if let Some(copies) = self.0.xl.pending_style_copies.get_mut(sheet) {
            *copies = std::mem::take(copies)
                .into_iter()
                .map(|(dest, source)| (order.position(dest), order.position(source)))
                .collect();
        }
    }

    /// Sorts the block `rect` on sheet `key` in place by `keys` (most
    /// significant first). `header` keeps the first row (first column for
    /// `left_to_right`) where it is; `None` guesses it like `xlGuess`.
    /// A key outside the block compares as blank. Does not check sheet
    /// protection — callers that need it check first.
    ///
    /// Formulas move with their row (column), their relative references
    /// adjusted as Excel does for a sort (like a copy by the distance moved);
    /// a formula the parser can't read moves unchanged.
    pub fn sort_block_on_sheet(
        &mut self,
        key: &str,
        rect: Rect,
        keys: &[SortKey],
        header: Option<bool>,
        left_to_right: bool,
        match_case: bool,
    ) {
        let Rect {
            start_row: r1,
            start_col: c1,
            end_row: r2,
            end_col: c2,
        } = rect;
        let sheet = key.to_lowercase();
        // Straight from the cells: one pass over the rows, with no tile cache.
        let width = (c2 - c1 + 1) as usize;
        let mut grid = vec![vec![Variant::Empty; width]; (r2 - r1 + 1) as usize];
        if let Some(cells) = self.0.xl.sheets.get(&sheet) {
            for (&(row, col), cell) in cells.iter_in((r1, c1), (r2, c2)) {
                grid[(row - r1) as usize][(col - c1) as usize] = cell.value.clone();
            }
        }
        // Work on lines: rows for top-to-bottom, columns for left-to-right.
        let mut lines = if left_to_right { transpose(grid) } else { grid };
        let base = if left_to_right { r1 } else { c1 };
        let offsets: Vec<usize> = keys
            .iter()
            .map(|k| k.index.checked_sub(base).map_or(usize::MAX, |o| o as usize))
            .collect();
        let header = header.unwrap_or_else(|| guess_header(&lines, &offsets));
        let skip = usize::from(header).min(lines.len());
        let keyed: Vec<(usize, &SortKey)> = offsets.iter().copied().zip(keys.iter()).collect();
        let mut order: Vec<usize> = (skip..lines.len()).collect();
        order.sort_by(|&a, &b| compare_lines(&lines[a], &lines[b], &keyed, match_case));
        if order.iter().copied().eq(skip..lines.len()) {
            return; // already in order: nothing moves
        }
        let mut destination: Vec<u32> = (0..lines.len() as u32).collect();
        for (new_index, &old_index) in order.iter().enumerate() {
            destination[old_index] = (skip + new_index) as u32;
        }
        let permutation = SortPermutation {
            rect,
            left_to_right,
            destination,
        };
        let errors: Vec<_> = self
            .0
            .xl
            .sheets
            .get(&sheet)
            .into_iter()
            .flat_map(|cells| {
                cells
                    .opaque_errors
                    .iter()
                    .copied()
                    .filter(|&(row, col)| rect_has_cell(rect, row, col))
                    .map(|pos| permutation.position(pos))
            })
            .collect();
        // Each cell's formula, by its position inside the block.
        let formulas: Vec<((u32, u32), String)> = self
            .0
            .xl
            .sheets
            .get(&sheet)
            .map(|cells| {
                cells
                    .iter_in((r1, c1), (r2, c2))
                    .filter_map(|(pos, cell)| cell.formula.clone().map(|f| (*pos, f)))
                    .collect()
            })
            .unwrap_or_default();
        let data: Vec<Vec<Variant>> = order
            .iter()
            .map(|&i| std::mem::take(&mut lines[i]))
            .collect();
        let rich_text = self.0.xl.rich_text_cells.get(&sheet).map(|map| {
            map.iter()
                .filter(|&(&(row, col), _)| rect_has_cell(rect, row, col))
                .map(|(&pos, text)| (permutation.position(pos), text.clone()))
                .collect::<Vec<_>>()
        });
        let start = (if left_to_right { c1 } else { r1 }) + skip as u32;
        if left_to_right {
            self.write_rect(&sheet, (r1, start), &transpose(data));
        } else {
            self.write_rect(&sheet, (start, c1), &data);
        }
        // The write registered its undo entry before replacing the cells.
        if self.0.xl.edit_transaction.is_none()
            && let Some(EditHistoryEntry::Cells(delta)) = self.0.xl.edit_undo.last_mut()
        {
            delta.sort_permutation = Some(permutation.inverse());
        }
        if let Some(rich_text) = rich_text {
            self.0
                .xl
                .rich_text_cells
                .entry(sheet.clone())
                .or_default()
                .extend(rich_text);
        }
        self.permute_sort_styles(&sheet, &permutation);
        let Some(cells) = self.0.xl.sheets.get_mut(&sheet) else {
            return;
        };
        if formulas.is_empty() {
            cells.opaque_errors.extend(errors);
            return;
        }
        let cache = self.0.xl.formula_ast_cache.get_mut(&sheet);
        let mut moved = Vec::with_capacity(formulas.len());
        for ((row, col), formula) in formulas {
            let target = permutation.position((row, col));
            let d_row = i64::from(target.0) - i64::from(row);
            let d_col = i64::from(target.1) - i64::from(col);
            let formula = match formula::offset_relative_references(&formula, d_row, d_col) {
                Ok(Some(rewritten)) => rewritten,
                Ok(None) | Err(_) => formula,
            };
            moved.push((target, formula));
        }
        let mut cache = cache;
        for (position, formula) in moved {
            if let Some(cell) = cells.get_mut(&position) {
                cell.formula = Some(formula);
            }
            if let Some(cache) = cache.as_deref_mut() {
                cache.remove(&position);
            }
        }
        // Cells whose formula moved away now hold a value only.
        if let Some(cache) = cache {
            cache.retain(|(row, col), _| {
                !((r1..=r2).contains(row) && (c1..=c2).contains(col))
                    || cells
                        .get(&(*row, *col))
                        .is_some_and(|c| c.formula.is_some())
            });
        }
        cells.opaque_errors.extend(errors);
        self.0.xl.formula_plan.remove(&sheet);
        self.0.xl.formula_dirty_cells.remove(&sheet);
        self.0.xl.workbook_formula_structure_dirty = true;
    }

    /// A sort key argument: a Range (`Range("B1")`, `r.Columns(2)`,
    /// `Cells(1, 2)`) or the address of one as text, on `sheet`.
    fn sort_key_range(&mut self, expr: &Expr, sheet: &str) -> Result<RangeRef, String> {
        match self.expr_to_object(expr) {
            Ok(ObjectRef::Range(range)) => return Ok(range),
            Ok(ObjectRef::Nothing) => return Err(OBJECT_NOT_SET.to_string()),
            Ok(_) => return Err("Sort: a sort key must be a Range".to_string()),
            Err(_) => {}
        }
        match self.eval_expr(expr)? {
            Variant::Str(addr) => {
                match self.worksheet_nav(
                    sheet.to_string(),
                    "range",
                    &[Expr::Str(addr.clone().into())],
                ) {
                    Ok(ObjectRef::Range(range)) => Ok(range),
                    _ => Err(format!("Sort: invalid sort key '{}'", addr)),
                }
            }
            _ => Err("Sort: a sort key must be a Range".to_string()),
        }
    }

    /// The column (or row, for `left_to_right`) a key range names, checked
    /// to lie inside the block being sorted — Excel's run-time error 1004
    /// "The sort reference is not valid" otherwise.
    fn sort_key_index(
        &self,
        key: &RangeRef,
        sheet: &str,
        block: Rect,
        left_to_right: bool,
    ) -> Result<u32, String> {
        let first = key
            .areas
            .first()
            .ok_or_else(|| "Sort: empty sort key".to_string())?;
        let (index, low, high) = if left_to_right {
            (first.start_row, block.start_row, block.end_row)
        } else {
            (first.start_col, block.start_col, block.end_col)
        };
        if key.sheet != sheet || index < low || index > high {
            return Err(
                "The sort reference is not valid: the sort key must be inside the range being sorted"
                    .to_string(),
            );
        }
        Ok(index)
    }

    /// `r.Sort Key1:=..., Order1:=..., Key2:=..., Header:=..., ...`
    pub(super) fn range_sort(&mut self, range: RangeRef, args: &[Expr]) -> Result<(), String> {
        let slots = bind_args(args, RANGE_SORT_PARAMS, "Range.Sort")?;
        let value = |vm: &mut Vm, i: usize| -> Result<Option<Variant>, String> {
            slots[i].map(|e| vm.eval_expr(e)).transpose()
        };
        let mut block = *range
            .single_rect()
            .ok_or_else(|| "Range.Sort: a multi-area range cannot be sorted".to_string())?;
        // A single cell sorts the region around it, as in Excel.
        if block.rows() == 1 && block.cols() == 1 {
            block = self.current_region(&range.sheet, block);
        }
        let orientation = match value(self, 10)? {
            Some(v) => as_int(&v, "Range.Sort Orientation")?,
            None => XL_TOP_TO_BOTTOM,
        };
        let left_to_right = orientation == XL_LEFT_TO_RIGHT;
        if let Some(v) = value(self, 8)?
            && as_int(&v, "Range.Sort OrderCustom")? > 1
        {
            return Err("Range.Sort: OrderCustom (built-in custom lists) is not supported; use SortFields.Add CustomOrder:=".to_string());
        }
        let mut keys = Vec::new();
        for (key_slot, order_slot, option_slot) in [(0, 1, 12), (2, 4, 13), (5, 6, 14)] {
            let Some(key_expr) = slots[key_slot] else {
                continue;
            };
            let key_range = self.sort_key_range(key_expr, &range.sheet)?;
            let index = self.sort_key_index(&key_range, &range.sheet, block, left_to_right)?;
            let descending = match value(self, order_slot)? {
                Some(v) => as_int(&v, "Range.Sort Order")? == XL_DESCENDING,
                None => false,
            };
            let text_as_number = match value(self, option_slot)? {
                Some(v) => as_int(&v, "Range.Sort DataOption")? == XL_SORT_TEXT_AS_NUMBERS,
                None => false,
            };
            keys.push(SortKey {
                index,
                descending,
                text_as_number,
                custom_order: None,
            });
        }
        if keys.is_empty() {
            return Err("Range.Sort: Key1 is required".to_string());
        }
        let header = match value(self, 7)? {
            Some(v) => match as_int(&v, "Range.Sort Header")? {
                XL_YES => Some(true),
                XL_GUESS => None,
                _ => Some(false),
            },
            None => Some(false),
        };
        let match_case = match value(self, 9)? {
            Some(v) => is_truthy(&v),
            None => false,
        };
        // Blank rows sort last, so the rows below the data need not be read
        // (`Range("A:C").Sort`).
        if !left_to_right {
            let used_end = self
                .used_part(&range.sheet, block)
                .map_or(block.start_row, |used| used.end_row);
            block.end_row = block.end_row.min(used_end.max(block.start_row));
        }
        let cells = u64::from(block.rows()) * u64::from(block.cols());
        if let Some(limit) = self.0.max_array_elements
            && cells > limit as u64
        {
            return Err(format!(
                "BUDGET: VBA array element limit exceeded ({cells} cells to sort; maximum is {limit})"
            ));
        }
        let display = self.sheet_display_name(&range.sheet);
        self.check_sheet_not_protected(&range.sheet, &display)?;
        self.sort_block_on_sheet(
            &range.sheet,
            block,
            &keys,
            header,
            left_to_right,
            match_case,
        );
        Ok(())
    }

    fn sort_state_key(sort: &SortRef) -> (String, String) {
        (sort.sheet.clone(), sort.table.clone().unwrap_or_default())
    }

    fn sort_state(&self, sort: &SortRef) -> SortState {
        self.0
            .xl
            .sort_states
            .get(&Vm::sort_state_key(sort))
            .cloned()
            .unwrap_or_default()
    }

    fn sort_state_mut(&mut self, sort: &SortRef) -> &mut SortState {
        self.0
            .xl
            .sort_states
            .entry(Vm::sort_state_key(sort))
            .or_default()
    }

    /// `ws.Sort` / `lo.Sort`.
    pub(super) fn sort_object(sheet: String, table: Option<String>) -> ObjectRef {
        ObjectRef::Sort(SortRef {
            sheet,
            table,
            kind: SortKind::Sort,
        })
    }

    /// One navigation step from a Sort object.
    pub(super) fn sort_nav(
        &mut self,
        sort: SortRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match (sort.kind, member) {
            (SortKind::Sort, "sortfields") if args.is_empty() => Ok(ObjectRef::Sort(SortRef {
                kind: SortKind::SortFields,
                ..sort
            })),
            (SortKind::Sort, "rng") if args.is_empty() => match self.sort_state(&sort).range {
                Some(range) => Ok(ObjectRef::Range(range)),
                None => Ok(ObjectRef::Nothing),
            },
            (SortKind::SortFields, "add" | "add2") => {
                let index = self.sort_fields_add(&sort, args, member)?;
                Ok(ObjectRef::Sort(SortRef {
                    kind: SortKind::SortField(index),
                    ..sort
                }))
            }
            (SortKind::SortFields, "item") => {
                let [item] = args else {
                    return Err("SortFields.Item takes one index".to_string());
                };
                let item = as_int(&self.eval_expr(item)?, "SortFields.Item")?;
                let count = self.sort_state(&sort).fields.len() as i64;
                if item < 1 || item > count {
                    return Err("Subscript out of range".to_string());
                }
                Ok(ObjectRef::Sort(SortRef {
                    kind: SortKind::SortField(item as usize - 1),
                    ..sort
                }))
            }
            (kind, member) => Err(format!(
                "{} member '{}' is not implemented",
                sort_type_name(&SortRef { kind, ..sort }),
                member
            )),
        }
    }

    /// `SortFields.Add Key:=..., SortOn:=..., Order:=..., CustomOrder:=...,
    /// DataOption:=...` — returns the new field's position.
    fn sort_fields_add(
        &mut self,
        sort: &SortRef,
        args: &[Expr],
        what: &str,
    ) -> Result<usize, String> {
        let what = format!("SortFields.{}", if what == "add2" { "Add2" } else { "Add" });
        let slots = bind_args(args, SORT_FIELDS_ADD_PARAMS, &what)?;
        let key_expr = slots[0].ok_or_else(|| format!("{}: Key is required", what))?;
        let key = self.sort_key_range(key_expr, &sort.sheet)?;
        if let Some(e) = slots[1]
            && as_int(&self.eval_expr(e)?, &what)? != 0
        {
            return Err(format!(
                "{}: sorting by cell color, font color or icon is not supported",
                what
            ));
        }
        let descending = match slots[2] {
            Some(e) => as_int(&self.eval_expr(e)?, &what)? == XL_DESCENDING,
            None => false,
        };
        let custom_order = match slots[3] {
            Some(e) => match self.eval_expr(e)? {
                Variant::Str(list) if !list.is_empty() => Some(
                    list.split(',')
                        .map(|item| item.trim().to_string())
                        .collect(),
                ),
                Variant::Str(_) | Variant::Empty => None,
                _ => {
                    return Err(format!(
                        "{}: CustomOrder must be a comma-separated list",
                        what
                    ));
                }
            },
            None => None,
        };
        let text_as_number = match slots[4] {
            Some(e) => as_int(&self.eval_expr(e)?, &what)? == XL_SORT_TEXT_AS_NUMBERS,
            None => false,
        };
        if let Some(e) = slots[5] {
            self.eval_expr(e)?;
            return Err(format!(
                "{}: SubField (rich data types) is not supported",
                what
            ));
        }
        let state = self.sort_state_mut(sort);
        state.fields.push(SortFieldSpec {
            key,
            descending,
            text_as_number,
            custom_order,
        });
        Ok(state.fields.len() - 1)
    }

    /// `.SortFields.Clear`, `.SetRange r`, `.Apply`, `.SortFields.Add ...`,
    /// `sf.Delete`.
    pub(super) fn sort_method(
        &mut self,
        sort: SortRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        match (sort.kind, method) {
            (SortKind::SortFields, "clear") if args.is_empty() => {
                self.sort_state_mut(&sort).fields.clear();
                Ok(())
            }
            (SortKind::SortFields, "add" | "add2") => {
                self.sort_fields_add(&sort, args, method)?;
                Ok(())
            }
            (SortKind::SortField(index), "delete") if args.is_empty() => {
                let fields = &mut self.sort_state_mut(&sort).fields;
                if index >= fields.len() {
                    return Err("SortField no longer exists".to_string());
                }
                fields.remove(index);
                Ok(())
            }
            (SortKind::Sort, "setrange") => {
                let [range] = args else {
                    return Err("Sort.SetRange takes one Range".to_string());
                };
                let range = match self.expr_to_object(range)? {
                    ObjectRef::Range(range) => range,
                    ObjectRef::Nothing => return Err(OBJECT_NOT_SET.to_string()),
                    _ => return Err("Sort.SetRange: expected a Range".to_string()),
                };
                if range.sheet != sort.sheet {
                    return Err(
                        "Sort.SetRange: the range must be on the sheet being sorted".to_string()
                    );
                }
                self.sort_state_mut(&sort).range = Some(range);
                Ok(())
            }
            (SortKind::Sort, "apply") if args.is_empty() => self.sort_apply(&sort),
            (kind, method) => Err(format!(
                "{} method '{}' is not implemented",
                sort_type_name(&SortRef { kind, ..sort }),
                method
            )),
        }
    }

    /// `.Apply`: sorts the range by every field, in the order they were added.
    fn sort_apply(&mut self, sort: &SortRef) -> Result<(), String> {
        let state = self.sort_state(sort);
        let left_to_right = state.orientation == XL_LEFT_TO_RIGHT;
        let (block, header) = match &sort.table {
            Some(name) => {
                let (block, has_header) = self.table_sort_block(&sort.sheet, name)?;
                (block, Some(has_header))
            }
            None => {
                let range = state.range.as_ref().ok_or_else(|| {
                    "Sort.Apply: no range to sort (call .SetRange first)".to_string()
                })?;
                let block = *range
                    .single_rect()
                    .ok_or_else(|| "Sort.Apply: a multi-area range cannot be sorted".to_string())?;
                let header = match state.header {
                    XL_YES => Some(true),
                    XL_GUESS => None,
                    _ => Some(false),
                };
                (block, header)
            }
        };
        if state.fields.is_empty() {
            return Err("Sort.Apply: no sort fields (call .SortFields.Add first)".to_string());
        }
        let mut keys = Vec::with_capacity(state.fields.len());
        for field in &state.fields {
            keys.push(SortKey {
                index: self.sort_key_index(&field.key, &sort.sheet, block, left_to_right)?,
                descending: field.descending,
                text_as_number: field.text_as_number,
                custom_order: field.custom_order.clone(),
            });
        }
        let display = self.sheet_display_name(&sort.sheet);
        self.check_sheet_not_protected(&sort.sheet, &display)?;
        self.sort_block_on_sheet(
            &sort.sheet,
            block,
            &keys,
            header,
            left_to_right,
            state.match_case,
        );
        Ok(())
    }

    /// `.Header = xlYes`, `.MatchCase = True`, `.Orientation = ...`,
    /// `.SortMethod = ...`; `sf.Order = xlDescending` on a field.
    pub(super) fn sort_property_set(
        &mut self,
        sort: SortRef,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        match (sort.kind, property) {
            (SortKind::Sort, "header") => {
                let header = as_int(value, "Sort.Header")?;
                if !matches!(header, XL_GUESS | XL_YES | XL_NO) {
                    return Err("Sort.Header must be xlYes, xlNo or xlGuess".to_string());
                }
                self.sort_state_mut(&sort).header = header;
            }
            (SortKind::Sort, "matchcase") => {
                self.sort_state_mut(&sort).match_case = is_truthy(value);
            }
            (SortKind::Sort, "orientation") => {
                let orientation = as_int(value, "Sort.Orientation")?;
                if !matches!(orientation, XL_TOP_TO_BOTTOM | XL_LEFT_TO_RIGHT) {
                    return Err(
                        "Sort.Orientation must be xlTopToBottom or xlLeftToRight".to_string()
                    );
                }
                self.sort_state_mut(&sort).orientation = orientation;
            }
            (SortKind::Sort, "sortmethod") => {
                self.sort_state_mut(&sort).sort_method = as_int(value, "Sort.SortMethod")?;
            }
            (SortKind::SortField(index), "order") => {
                let descending = as_int(value, "SortField.Order")? == XL_DESCENDING;
                let field = self
                    .sort_state_mut(&sort)
                    .fields
                    .get_mut(index)
                    .ok_or_else(|| "SortField no longer exists".to_string())?;
                field.descending = descending;
            }
            (SortKind::SortField(index), "dataoption") => {
                let text_as_number =
                    as_int(value, "SortField.DataOption")? == XL_SORT_TEXT_AS_NUMBERS;
                let field = self
                    .sort_state_mut(&sort)
                    .fields
                    .get_mut(index)
                    .ok_or_else(|| "SortField no longer exists".to_string())?;
                field.text_as_number = text_as_number;
            }
            (kind, property) => {
                return Err(format!(
                    "{} property '{}' can't be set here",
                    sort_type_name(&SortRef { kind, ..sort }),
                    property
                ));
            }
        }
        Ok(())
    }

    /// Reads `.Header`, `.MatchCase`, `.Orientation`, `.SortMethod`,
    /// `.SortFields.Count`, a field's `.Order`/`.DataOption`.
    pub(super) fn sort_member_value(
        &mut self,
        sort: SortRef,
        member: &str,
    ) -> Result<Variant, String> {
        let state = self.sort_state(&sort);
        match (sort.kind, member) {
            (SortKind::Sort, "header") => Ok(Variant::Integer(state.header)),
            (SortKind::Sort, "matchcase") => Ok(Variant::Boolean(state.match_case)),
            (SortKind::Sort, "orientation") => Ok(Variant::Integer(state.orientation)),
            (SortKind::Sort, "sortmethod") => Ok(Variant::Integer(state.sort_method)),
            (SortKind::SortFields, "count") => Ok(Variant::Integer(state.fields.len() as i64)),
            (SortKind::SortField(index), "order" | "dataoption") => {
                let field = state
                    .fields
                    .get(index)
                    .ok_or_else(|| "SortField no longer exists".to_string())?;
                Ok(Variant::Integer(if member == "order" {
                    if field.descending { 2 } else { 1 }
                } else {
                    i64::from(field.text_as_number)
                }))
            }
            (kind, member) => Err(format!(
                "{} property '{}' is not implemented",
                sort_type_name(&SortRef { kind, ..sort }),
                member
            )),
        }
    }
}
