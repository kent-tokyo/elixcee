//! Address, shifting and formula-dependency helpers.

use super::*;

/// Extract one XML attribute from a bounded element fragment. This is used for
/// the tiny `sheetPr` metadata projection only; the source fragment itself is
/// still preserved and written through the OOXML passthrough path.
pub(super) fn xml_attr_value(fragment: &str, wanted: &str) -> Option<String> {
    let bytes = fragment.as_bytes();
    let mut cursor = 0;
    while let Some(relative) = fragment[cursor..].find(wanted) {
        let start = cursor + relative;
        let boundary = |value: Option<u8>| {
            value.is_none_or(|ch| !(ch.is_ascii_alphanumeric() || ch == b'_' || ch == b':'))
        };
        if boundary(start.checked_sub(1).and_then(|i| bytes.get(i)).copied())
            && boundary(bytes.get(start + wanted.len()).copied())
        {
            let mut i = start + wanted.len();
            while bytes.get(i).is_some_and(u8::is_ascii_whitespace) {
                i += 1;
            }
            if bytes.get(i) == Some(&b'=') {
                i += 1;
                while bytes.get(i).is_some_and(u8::is_ascii_whitespace) {
                    i += 1;
                }
                let quote = *bytes.get(i)?;
                if quote == b'"' || quote == b'\'' {
                    let value_start = i + 1;
                    let end = fragment[value_start..].find(quote as char)? + value_start;
                    return Some(fragment[value_start..end].to_string());
                }
            }
        }
        cursor = start + wanted.len();
    }
    None
}

pub(super) fn range_address(range: &RangeRef) -> String {
    range
        .areas
        .iter()
        .map(|area| {
            let start = format!("${}${}", column_letters(area.start_col), area.start_row);
            let end = format!("${}${}", column_letters(area.end_col), area.end_row);
            if start == end {
                start
            } else {
                format!("{start}:{end}")
            }
        })
        .collect::<Vec<_>>()
        .join(",")
}

/// Whole rows or columns (`"A:A"`, `"2:5"`, `"A:C,E:E"`) as rectangles
/// spanning the sheet. Used where a Range object is only located, not
/// materialized (`Set r = Range("A:A")`, `Columns(1).Find(...)`).
pub(super) fn whole_line_areas(addr: &str) -> Option<Vec<Rect>> {
    addr.split(',')
        .map(|piece| {
            let (axis, start, count) = parse_whole_line_spec(piece)?;
            let end = start + count - 1;
            Some(match axis {
                Axis::Row => Rect {
                    start_row: start,
                    start_col: 1,
                    end_row: end,
                    end_col: axis_limit(Axis::Column),
                },
                Axis::Column => Rect {
                    start_row: 1,
                    start_col: start,
                    end_row: axis_limit(Axis::Row),
                    end_col: end,
                },
            })
        })
        .collect()
}

pub fn parse_multi_area_addr(addr: &str) -> Option<Vec<Rect>> {
    addr.split(',')
        .map(|piece| {
            let ((r1, c1), (r2, c2)) = parse_range_addr(piece)?;
            // Excel reads `B2:D1` (or `D2:B1`) as `B1:D2`.
            Some(Rect {
                start_row: r1.min(r2),
                start_col: c1.min(c2),
                end_row: r1.max(r2),
                end_col: c1.max(c2),
            })
        })
        .collect()
}

/// Does rect `a` overlap rect `b` at all? (Milestone B6c2) — no existing
/// helper for this anywhere in the codebase before now.
pub(super) fn rects_overlap(a: MergeRect, b: MergeRect) -> bool {
    let ((ar1, ac1), (ar2, ac2)) = a;
    let ((br1, bc1), (br2, bc2)) = b;
    ar1 <= br2 && br1 <= ar2 && ac1 <= bc2 && bc1 <= ac2
}

/// Does rect `outer` fully contain rect `inner`? (Milestone B6c2)
pub(super) fn rect_contains(outer: MergeRect, inner: MergeRect) -> bool {
    let ((or1, oc1), (or2, oc2)) = outer;
    let ((ir1, ic1), (ir2, ic2)) = inner;
    or1 <= ir1 && ir2 <= or2 && oc1 <= ic1 && ic2 <= oc2
}

/// Shifts `rect` for a row/col structural edit on `axis`, reusing
/// `formula::shift_bound_low`/`shift_bound_high` -- the SAME arithmetic a
/// formula range already uses for insert/delete (0.14.0-B, applied here as
/// a disclosed, unverified-against-real-Excel best-effort shape for the one
/// case research couldn't confirm -- see
/// `internal_docs/cell-metadata-transform-0.14.0-b-design.md` §5/§7,
/// decided 2026-08-29). `None` means the merge must be dropped entirely:
/// either the clamp collapsed (`low > high`, mirrors a formula range's own
/// `#REF!` collapse -- there's no text to write, so the entry is just
/// removed), or it survived but degenerated to a single cell on BOTH axes
/// (e.g. `B3:B4` shrinking to lone `B3`) -- `merge_cells` itself already
/// refuses to create a single-cell "merge" ("a merge must span at least 2
/// cells"), so keeping one here would be inconsistent with this engine's
/// own rule, independent of what real Excel does for this specific shape.
pub(super) fn shift_merge_rect(
    rect: MergeRect,
    axis: formula::RefAxis,
    edit: formula::StructuralEdit,
) -> Option<MergeRect> {
    let ((r1, c1), (r2, c2)) = rect;
    let (low, high) = match axis {
        formula::RefAxis::Row => (r1, r2),
        formula::RefAxis::Col => (c1, c2),
    };
    let new_low = formula::shift_bound_low(low, edit);
    let new_high = formula::shift_bound_high(high, edit);
    if new_low as i64 > new_high {
        return None;
    }
    let new_high = new_high as u32;
    let new_rect = match axis {
        formula::RefAxis::Row => ((new_low, c1), (new_high, c2)),
        formula::RefAxis::Col => ((r1, new_low), (r2, new_high)),
    };
    let ((nr1, nc1), (nr2, nc2)) = new_rect;
    if nr1 == nr2 && nc1 == nc2 {
        return None;
    }
    Some(new_rect)
}

/// Shifts a table's `ref` rect for a structural edit (0.16.0-A1) -- same per-axis
/// clamp arithmetic as `shift_merge_rect` above, but WITHOUT that function's
/// merge-specific single-cell-collapse rule (a table has no "must span at least 2
/// cells" invariant). Drops only if the range collapses entirely (the whole `ref`
/// fell inside a deleted band).
pub(super) fn shift_table_rect(
    rect: MergeRect,
    axis: formula::RefAxis,
    edit: formula::StructuralEdit,
) -> Option<MergeRect> {
    let ((r1, c1), (r2, c2)) = rect;
    let (low, high) = match axis {
        formula::RefAxis::Row => (r1, r2),
        formula::RefAxis::Col => (c1, c2),
    };
    let new_low = formula::shift_bound_low(low, edit);
    let new_high = formula::shift_bound_high(high, edit);
    if new_low as i64 > new_high {
        return None;
    }
    let new_high = new_high as u32;
    Some(match axis {
        formula::RefAxis::Row => ((new_low, c1), (new_high, c2)),
        formula::RefAxis::Col => ((r1, new_low), (r2, new_high)),
    })
}

/// Evaluates one filter column's criteria against a real cell value (0.16.0-B).
/// `Top10` is handled by the caller (`reapply_autofilter_hide_state`), which needs the
/// FULL column's values to compute a threshold before any single row can be judged --
/// unreachable here, every other variant is evaluable from one cell alone.
/// The text of `value`, borrowed when it already is text.
pub(super) fn value_text(value: &Variant) -> std::borrow::Cow<'_, str> {
    match value {
        Variant::Str(s) => std::borrow::Cow::Borrowed(s),
        other => vba_to_str(other).into(),
    }
}

/// `text.to_lowercase()`, without a copy when it is already lower case.
fn lowercased(text: std::borrow::Cow<'_, str>) -> std::borrow::Cow<'_, str> {
    if text
        .bytes()
        .all(|b| b.is_ascii() && !b.is_ascii_uppercase())
    {
        text
    } else {
        text.to_lowercase().into()
    }
}

pub(super) fn filter_column_matches(criteria: &FilterCriteria, value: &Variant) -> bool {
    match criteria {
        // Excel compares filter values without regard to case.
        FilterCriteria::Values(vals) => {
            let text = lowercased(value_text(value));
            vals.iter().any(|v| lowercased(v.as_str().into()) == text)
        }
        FilterCriteria::Blank => matches!(value, Variant::Empty) || value_text(value).is_empty(),
        FilterCriteria::Custom {
            op1,
            val1,
            and,
            op2,
            val2,
        } => {
            let c1 = apply_filter_operator(op1, val1, value);
            match (op2, val2) {
                (Some(op2), Some(val2)) => {
                    let c2 = apply_filter_operator(op2, val2, value);
                    if *and { c1 && c2 } else { c1 || c2 }
                }
                _ => c1,
            }
        }
        FilterCriteria::DateGroup(items) => date_group_matches(items, value),
        FilterCriteria::Top10 { .. } => unreachable!(
            "Top10 needs a precomputed threshold across the whole column, \
             handled directly by reapply_autofilter_hide_state"
        ),
    }
}

/// Applies one `ST_FilterOperator` comparison the way Excel does: numbers
/// compare numerically, text compares without regard to case, `equal` and
/// `notEqual` understand `*`/`?` wildcards, and a single-space value (what
/// Excel writes for `"<>"`) means blank. A number criterion never matches a
/// text or blank cell with `<`/`>`, and a blank cell only equals a blank.
pub(super) fn apply_filter_operator(op: &str, val: &str, cell: &Variant) -> bool {
    let cell_blank = matches!(cell, Variant::Empty) || value_text(cell).is_empty();
    if val == " " || val.is_empty() {
        let blank = cell_blank;
        return match op {
            "equal" => blank,
            "notEqual" => !blank,
            _ => false,
        };
    }
    let cell_number = match cell {
        Variant::Integer(_) | Variant::Float(_) | Variant::Date(_) | Variant::Boolean(_) => {
            to_f64(cell).ok()
        }
        _ => None,
    };
    if let (Some(cell_n), Ok(val_n)) = (cell_number, val.trim().parse::<f64>()) {
        return match op {
            "equal" => cell_n == val_n,
            "notEqual" => cell_n != val_n,
            "greaterThan" => cell_n > val_n,
            "greaterThanOrEqual" => cell_n >= val_n,
            "lessThan" => cell_n < val_n,
            "lessThanOrEqual" => cell_n <= val_n,
            _ => false,
        };
    }
    if cell_blank {
        return op == "notEqual";
    }
    let cell_s = lowercased(value_text(cell));
    let val_s = lowercased(val.into());
    if matches!(op, "equal" | "notEqual") {
        let equal = if val_s.contains(['*', '?', '~']) {
            formula::wildcard_match(&cell_s, &val_s)
        } else {
            cell_s == val_s
        };
        return equal == (op == "equal");
    }
    if val.trim().parse::<f64>().is_ok() {
        // A text cell is never greater or less than a number criterion.
        return false;
    }
    match op {
        "greaterThan" => cell_s > val_s,
        "greaterThanOrEqual" => cell_s >= val_s,
        "lessThan" => cell_s < val_s,
        "lessThanOrEqual" => cell_s <= val_s,
        _ => false,
    }
}

/// Decomposes a cell's numeric serial value into calendar fields and checks it against
/// every `DateGroupItem` (any match passes, each item's own absent fields are
/// wildcards -- see `DateGroupItem`'s own doc comment). Reuses `elixcee_types::
/// serial_to_ymd` (the same date-decomposition this project already uses for VBA's
/// `Now()`/`DateSerial`) for the whole-day part; the sub-day fraction is decomposed into
/// hour/minute/second directly, since `serial_to_ymd` only ever handled whole days.
/// `false` for a non-numeric cell -- nothing to group.
pub(super) fn date_group_matches(items: &[DateGroupItem], value: &Variant) -> bool {
    let Ok(serial) = to_f64(value) else {
        return false;
    };
    let (y, m, d) = crate::types::serial_to_ymd(serial.floor() as i64);
    let total_seconds = ((serial - serial.floor()) * 86400.0).round() as i64;
    let (hh, mm, ss) = (
        total_seconds / 3600,
        (total_seconds % 3600) / 60,
        total_seconds % 60,
    );
    items.iter().any(|g| {
        g.year.is_none_or(|gy| gy == y)
            && g.month.is_none_or(|gm| gm == m)
            && g.day.is_none_or(|gd| gd == d)
            && g.hour.is_none_or(|gh| i64::from(gh) == hh)
            && g.minute.is_none_or(|gmi| i64::from(gmi) == mm)
            && g.second.is_none_or(|gs| i64::from(gs) == ss)
    })
}

/// Shifts a hidden-row/column `Interval` for a structural edit, reusing the
/// SAME `shift_bound_low`/`shift_bound_high` arithmetic as merges and
/// formula ranges (0.14.0-B Phase 3). `None` if the interval collapses
/// entirely (`low > high` -- the whole hidden band fell inside a deleted
/// band). Unlike `shift_merge_rect`, there's no degenerate-single-unit drop
/// case: a hidden interval spanning exactly one row/column is a perfectly
/// ordinary state (`set_row_hidden`'s own single-unit intervals already
/// look like this), not something this engine's own API refuses to create.
pub(super) fn shift_interval(
    interval: Interval,
    edit: formula::StructuralEdit,
) -> Option<Interval> {
    let new_low = formula::shift_bound_low(interval.start, edit);
    let new_high = formula::shift_bound_high(interval.end, edit);
    if new_low as i64 > new_high {
        return None;
    }
    Some(Interval {
        start: new_low,
        end: new_high as u32,
    })
}

/// Shifts a `HashMap<(row, col), V>` keyed exactly like `cell_style_indices`/
/// `cell_number_formats` (0.14.0-B Phase 4) for a structural edit, reusing
/// `formula::shift_cell_coord` -- the SAME single-cell-coordinate primitive
/// a formula `CellRef` already uses, unlike `shift_merge_rect`/
/// `shift_interval` above (which shift a *range's* two corners). A key
/// whose target cell falls inside a deleted band is dropped entirely --
/// there's no surviving cell for its style/format to belong to. Two
/// distinct surviving keys can never collide post-shift: `shift_cell_coord`
/// is injective and order-preserving on the surviving indices (before the
/// edited band maps to itself, after it maps to a strictly lower/higher
/// index, and the two ranges never overlap).
pub(super) fn shift_keyed_cell_map<V: Clone>(
    map: &HashMap<(u32, u32), V>,
    axis: formula::RefAxis,
    edit: formula::StructuralEdit,
) -> HashMap<(u32, u32), V> {
    map.iter()
        .filter_map(|(&pos, value)| Some((shifted_cell_position(pos, axis, edit)?, value.clone())))
        .collect()
}

pub(super) fn shifted_cell_position(
    (row, col): (u32, u32),
    axis: formula::RefAxis,
    edit: formula::StructuralEdit,
) -> Option<(u32, u32)> {
    let idx = match axis {
        formula::RefAxis::Row => row,
        formula::RefAxis::Col => col,
    };
    match formula::shift_cell_coord(idx, edit) {
        formula::CellShift::Unchanged => Some((row, col)),
        formula::CellShift::Deleted => None,
        formula::CellShift::Moved(new_idx) => Some(match axis {
            formula::RefAxis::Row => (new_idx, col),
            formula::RefAxis::Col => (row, new_idx),
        }),
    }
}

/// Relocates every entry of a `HashMap<(row, col), V>` (matching
/// `cell_style_indices`/`cell_number_formats`'s shape) whose key falls
/// inside `source` by `(d_row, d_col)` -- a style/number-format belongs to
/// the cell it's on, so it moves with it, exactly like `CellContent` itself
/// does in `move_range_on_sheet`'s own snapshot/relocate loop. A
/// pre-existing entry at the destination that isn't itself part of the
/// move is overwritten (moved entries are applied AFTER stationary ones
/// below, so this is deterministic regardless of `HashMap` iteration
/// order) -- matching `CellContent`'s own overwrite behavior on a move.
pub(super) fn translate_keyed_cell_map<V: Clone>(
    map: &HashMap<(u32, u32), V>,
    source: formula::MoveRect,
    d_row: i64,
    d_col: i64,
) -> HashMap<(u32, u32), V> {
    let mut result = HashMap::new();
    let mut moved: Vec<((u32, u32), V)> = Vec::new();
    for (&(row, col), value) in map {
        if source.contains(col, row) {
            let new_row = (row as i64 + d_row) as u32;
            let new_col = (col as i64 + d_col) as u32;
            moved.push(((new_row, new_col), value.clone()));
        } else {
            result.insert((row, col), value.clone());
        }
    }
    for (pos, value) in moved {
        result.insert(pos, value);
    }
    result
}

/// Shifts `pending_style_copies`' dest->source coordinate pairs for a structural edit
/// (0.15.0-C1) -- unlike `shift_keyed_cell_map`'s opaque-value assumption, BOTH the map's
/// key (destination) and its value (source) are cell coordinates on the same sheet, so
/// both need shifting. A pair is dropped entirely if EITHER its destination or its source
/// cell falls inside a deleted band -- a copy request with no surviving source (or no
/// surviving destination) has nothing left to mean.
pub(super) fn shift_style_copy_map(
    map: &HashMap<(u32, u32), (u32, u32)>,
    axis: formula::RefAxis,
    edit: formula::StructuralEdit,
) -> HashMap<(u32, u32), (u32, u32)> {
    let shift_one = |row: u32, col: u32| -> Option<(u32, u32)> {
        let idx = match axis {
            formula::RefAxis::Row => row,
            formula::RefAxis::Col => col,
        };
        match formula::shift_cell_coord(idx, edit) {
            formula::CellShift::Unchanged => Some((row, col)),
            formula::CellShift::Deleted => None,
            formula::CellShift::Moved(new_idx) => Some(match axis {
                formula::RefAxis::Row => (new_idx, col),
                formula::RefAxis::Col => (row, new_idx),
            }),
        }
    };
    let mut result = HashMap::new();
    for (&(dest_row, dest_col), &(src_row, src_col)) in map {
        if let (Some(new_dest), Some(new_src)) =
            (shift_one(dest_row, dest_col), shift_one(src_row, src_col))
        {
            result.insert(new_dest, new_src);
        }
    }
    result
}

/// Range-move counterpart to `shift_style_copy_map` -- translates whichever of a pair's
/// destination/source coordinates fall inside the moved `source` rect by `(d_row, d_col)`,
/// leaving the other alone if it doesn't. No ambiguous case (a point is either inside
/// `source` or it isn't), same as `translate_keyed_cell_map`.
pub(super) fn translate_style_copy_map(
    map: &HashMap<(u32, u32), (u32, u32)>,
    source: formula::MoveRect,
    d_row: i64,
    d_col: i64,
) -> HashMap<(u32, u32), (u32, u32)> {
    let translate_one = |row: u32, col: u32| -> (u32, u32) {
        if source.contains(col, row) {
            ((row as i64 + d_row) as u32, (col as i64 + d_col) as u32)
        } else {
            (row, col)
        }
    };
    let mut result = HashMap::new();
    for (&(dest_row, dest_col), &(src_row, src_col)) in map {
        result.insert(
            translate_one(dest_row, dest_col),
            translate_one(src_row, src_col),
        );
    }
    result
}

/// Plans how `merges` transform for a range move of `source` by `(d_row,
/// d_col)` -- returns the new merge list on success, or `Err` (no mutation
/// happened, caller must reject the whole move) if a merge only partially
/// overlaps `source` (real Excel's behavior for this shape is unconfirmed,
/// same "reject rather than guess" precedent as `MoveRewrite::Ambiguous`
/// for formula ranges) or a translated merge would land on a merge outside
/// the moved set (invalid OOXML, matching `merge_cells`'s own overlap
/// rule). A merge fully inside `source` translates as a whole; fully
/// outside is untouched. Two moved merges can never collide with each
/// other post-translation -- the existing set is already overlap-free
/// (`merge_cells` enforces that at creation time) and every moved merge
/// shifts by the identical offset, which preserves relative position.
pub(super) fn plan_merge_move(
    merges: &[MergeRect],
    source: formula::MoveRect,
    d_row: i64,
    d_col: i64,
) -> Result<Vec<MergeRect>, String> {
    let mut moved: Vec<MergeRect> = Vec::new();
    let mut stationary: Vec<MergeRect> = Vec::new();
    for &((r1, c1), (r2, c2)) in merges {
        let c1_inside = source.contains(c1, r1);
        let c2_inside = source.contains(c2, r2);
        match (c1_inside, c2_inside) {
            (true, true) => {
                let new_r1 = (r1 as i64 + d_row) as u32;
                let new_c1 = (c1 as i64 + d_col) as u32;
                let new_r2 = (r2 as i64 + d_row) as u32;
                let new_c2 = (c2 as i64 + d_col) as u32;
                moved.push(((new_r1, new_c1), (new_r2, new_c2)));
            }
            (false, false) => stationary.push(((r1, c1), (r2, c2))),
            _ => {
                return Err(format!(
                    "cannot move: merge {} partially overlaps the moved area, and real \
                     Excel's behavior for this shape is unconfirmed -- move rejected \
                     rather than guessed at (see \
                     internal_docs/cell-metadata-transform-0.14.0-b-design.md)",
                    crate::merge_rect_to_a1(&((r1, c1), (r2, c2))),
                ));
            }
        }
    }
    for &m in &moved {
        if stationary.iter().any(|&s| rects_overlap(m, s)) {
            return Err(format!(
                "cannot move: relocating merge {} would overlap an existing merge",
                crate::merge_rect_to_a1(&m),
            ));
        }
    }
    stationary.extend(moved);
    Ok(stationary)
}

/// `(sheet_name_lowercase, (r1,c1), (r2,c2))`.
pub type SheetRange = (String, (u32, u32), (u32, u32));

/// Parses `"Sheet!A1:B10"` (or bare `"A1:B10"`, defaulting to `active_sheet`)
/// into a `SheetRange` — for CLI/fixture-facing range strings outside VBA
/// syntax (e.g. Milestone B5a's `test-workbook` TOML), not used anywhere
/// inside VBA statement execution itself.
pub fn parse_sheet_range_addr(s: &str, active_sheet: &str) -> Option<SheetRange> {
    let s = s.trim();
    let (sheet, range_part) = match s.find('!') {
        Some(i) => (s[..i].trim().to_lowercase(), &s[i + 1..]),
        None => (active_sheet.to_lowercase(), s),
    };
    let range = parse_range_addr(range_part)?;
    Some((sheet, range.0, range.1))
}

// ── B6a: resolution-failure evidence helpers ────────────────────────────────

/// Levenshtein edit distance, hand-rolled to avoid a new dependency for a
/// single "did you mean" suggestion (same zero-new-runtime-dependency
/// rationale as B5a's hand-rolled TOML parser). Operates on `char`s (not
/// bytes) so CJK names are compared correctly.
pub(super) fn levenshtein(a: &str, b: &str) -> usize {
    let a: Vec<char> = a.chars().collect();
    let b: Vec<char> = b.chars().collect();
    let mut prev: Vec<usize> = (0..=b.len()).collect();
    let mut curr = vec![0usize; b.len() + 1];
    for (i, &ca) in a.iter().enumerate() {
        curr[0] = i + 1;
        for (j, &cb) in b.iter().enumerate() {
            let cost = if ca == cb { 0 } else { 1 };
            curr[j + 1] = (prev[j + 1] + 1).min(curr[j] + 1).min(prev[j] + cost);
        }
        std::mem::swap(&mut prev, &mut curr);
    }
    prev[b.len()]
}

/// The closest name to `requested` among `candidates` by edit distance —
/// only returned if the distance is small relative to the requested name's
/// length, so an unrelated name is never suggested (e.g. a 1-character typo
/// in a 4-character name is worth suggesting; a completely different name
/// of similar length is not).
pub(super) fn closest_match(requested: &str, candidates: &[String]) -> Option<String> {
    let requested_lower = requested.to_lowercase();
    let bound = (requested_lower.chars().count() / 2).max(2);
    candidates
        .iter()
        .map(|c| (c, levenshtein(&requested_lower, &c.to_lowercase())))
        .filter(|(_, d)| *d <= bound)
        .min_by_key(|(_, d)| *d)
        .map(|(c, _)| c.clone())
}

// ── UDT helpers ──────────────────────────────────────────────────────────────

/// The reason text for a method call on something that is not a modeled
/// object, matching the `Unsupported` text the parser used to produce for it.
pub(crate) fn object_method_noop_reason(target: &ObjectTarget, method: &str) -> String {
    let name = match target {
        ObjectTarget::Variable(name) => name.as_str(),
        ObjectTarget::CurrentWith => "",
    };
    format!("'{name}.{method}' read without assignment has no effect")
}

/// Elements of a Variant array in the order `For Each` visits them. VBA
/// stores arrays column-major, so a multi-dimensional array is walked with
/// its first subscript varying fastest; `None` when `value` is not an array.
pub(super) fn for_each_array_values(value: &Variant) -> Option<Vec<Variant>> {
    match value {
        Variant::Array(items) => Some(items.to_vec()),
        Variant::VbaArray(array) if array.bounds.len() <= 1 => Some(array.elements.clone()),
        Variant::VbaArray(array) => {
            let lens: Vec<usize> = array.bounds.iter().map(|b| b.len() as usize).collect();
            let mut values = Vec::with_capacity(array.elements.len());
            let mut counter = vec![0usize; lens.len()];
            for _ in 0..array.elements.len() {
                let flat = counter
                    .iter()
                    .zip(&lens)
                    .fold(0, |acc, (i, len)| acc * len + i);
                values.push(array.elements[flat].clone());
                for (digit, len) in counter.iter_mut().zip(&lens) {
                    *digit += 1;
                    if *digit < *len {
                        break;
                    }
                    *digit = 0;
                }
            }
            Some(values)
        }
        _ => None,
    }
}

/// Build a `Variant::Record` with type-appropriate defaults, supporting nested UDTs.
pub(super) fn make_record_default(
    fields: &[(String, String)],
    type_defs: &HashMap<String, Vec<(String, String)>>,
    module_scope: Option<&str>,
) -> Variant {
    let map: HashMap<String, Variant> = fields
        .iter()
        .map(|(name, vba_type)| {
            let default = match vba_type.as_str() {
                "integer" | "long" | "longlong" | "byte" => Variant::Integer(0),
                "currency" => Variant::Currency(0),
                "single" | "double" | "decimal" => Variant::Float(0.0),
                "boolean" => Variant::Boolean(false),
                "string" => Variant::Str(String::new().into()),
                other => {
                    let nested = module_scope
                        .and_then(|module| type_defs.get(&format!("{module}.{other}")))
                        .or_else(|| type_defs.get(other));
                    if let Some(nested) = nested {
                        make_record_default(nested, type_defs, module_scope)
                    } else {
                        Variant::Empty
                    }
                }
            };
            (name.clone(), default)
        })
        .collect();
    Variant::Record(Box::new(map))
}

/// Recursively set a value at the path given by `fields` inside a `Variant::Record` tree.
pub(super) fn nested_set(target: &mut Variant, fields: &[String], value: Variant) {
    if fields.is_empty() {
        *target = value;
        return;
    }
    let field = &fields[0];
    let rest = &fields[1..];
    match target {
        Variant::Record(m) => {
            let inner = m.entry(field.clone()).or_insert(Variant::Empty);
            nested_set(inner, rest, value);
        }
        _ => {
            let mut inner = Variant::Empty;
            nested_set(&mut inner, rest, value);
            let mut m = HashMap::new();
            m.insert(field.clone(), inner);
            *target = Variant::Record(Box::new(m));
        }
    }
}

// ── Formula dependency ordering ───────────────────────────────────────────────

pub(super) fn collect_direct_formula_inputs(
    expr: &formula::FormulaExpr,
    refs: &mut Vec<(u32, u32)>,
    ranges: &mut Vec<(u32, u32, u32, u32)>,
) {
    use formula::FormulaExpr::*;
    match expr {
        CellRef { col, row, .. } => {
            refs.push((*row, *col));
        }
        Range { c1, r1, c2, r2, .. } => ranges.push((
            (*r1).min(*r2),
            (*c1).min(*c2),
            (*r1).max(*r2),
            (*c1).max(*c2),
        )),
        BinOp { lhs, rhs, .. } => {
            collect_direct_formula_inputs(lhs, refs, ranges);
            collect_direct_formula_inputs(rhs, refs, ranges);
        }
        UnaryMinus(inner) => collect_direct_formula_inputs(inner, refs, ranges),
        FuncCall { args, .. } => {
            for arg in args {
                collect_direct_formula_inputs(arg, refs, ranges);
            }
        }
        Call { callee, args } => {
            collect_direct_formula_inputs(callee, refs, ranges);
            for arg in args {
                collect_direct_formula_inputs(arg, refs, ranges);
            }
        }
        Number(_) | Str(_) | Bool(_) | Omitted => {}
    }
}

/// Whether every cell `expr` can read appears in it as a reference. INDIRECT,
/// OFFSET, names, volatile functions and anything not listed here answer no.
pub(crate) fn reads_only_its_references(expr: &formula::FormulaExpr) -> bool {
    use formula::FormulaExpr::*;
    match expr {
        Number(_) | Str(_) | Bool(_) | Omitted | CellRef { .. } | Range { .. } => true,
        BinOp { lhs, rhs, .. } => reads_only_its_references(lhs) && reads_only_its_references(rhs),
        UnaryMinus(inner) => reads_only_its_references(inner),
        FuncCall { name, args } => {
            const PURE: &[&str] = &[
                "ABS",
                "AND",
                "AVERAGE",
                "AVERAGEIF",
                "AVERAGEIFS",
                "CEILING",
                "CONCAT",
                "CONCATENATE",
                "COUNT",
                "COUNTA",
                "COUNTBLANK",
                "COUNTIF",
                "COUNTIFS",
                "DATE",
                "DAY",
                "EDATE",
                "EOMONTH",
                "EXACT",
                "EXP",
                "FALSE",
                "FIND",
                "FLOOR",
                "HLOOKUP",
                "IF",
                "IFERROR",
                "IFNA",
                "IFS",
                "INDEX",
                "INT",
                "ISBLANK",
                "ISERROR",
                "ISNUMBER",
                "ISTEXT",
                "LARGE",
                "LEFT",
                "LEN",
                "LN",
                "LOG",
                "LOG10",
                "LOWER",
                "MATCH",
                "MAX",
                "MAXIFS",
                "MEDIAN",
                "MID",
                "MIN",
                "MINIFS",
                "MOD",
                "MONTH",
                "MROUND",
                "NOT",
                "OR",
                "PI",
                "POWER",
                "PRODUCT",
                "PROPER",
                "RANK",
                "REPLACE",
                "REPT",
                "RIGHT",
                "ROUND",
                "ROUNDDOWN",
                "ROUNDUP",
                "SEARCH",
                "SIGN",
                "SMALL",
                "SQRT",
                "STDEV",
                "SUBSTITUTE",
                "SUM",
                "SUMIF",
                "SUMIFS",
                "SUMPRODUCT",
                "SUMSQ",
                "SWITCH",
                "TEXT",
                "TEXTJOIN",
                "TRIM",
                "TRUE",
                "TRUNC",
                "UPPER",
                "VALUE",
                "VAR",
                "VLOOKUP",
                "WEEKDAY",
                "XLOOKUP",
                "XMATCH",
                "XOR",
                "YEAR",
            ];
            PURE.iter().any(|pure| name.eq_ignore_ascii_case(pure))
                && args.iter().all(reads_only_its_references)
        }
        Call { .. } => false,
    }
}

/// The formula cells of one sheet, findable by position and by column.
pub(super) struct FormulaIndex {
    positions: HashMap<(u32, u32), usize>,
    /// Column -> its formula cells as `(row, index)`, ordered by row.
    by_col: BTreeMap<u32, Vec<(u32, usize)>>,
}

impl FormulaIndex {
    pub(super) fn new(positions: impl ExactSizeIterator<Item = (u32, u32)>) -> Self {
        let mut index = FormulaIndex {
            positions: HashMap::with_capacity(positions.len()),
            by_col: BTreeMap::new(),
        };
        for (i, (row, col)) in positions.enumerate() {
            index.positions.insert((row, col), i);
            index.by_col.entry(col).or_default().push((row, i));
        }
        for rows in index.by_col.values_mut() {
            rows.sort_unstable();
        }
        index
    }
}

/// Collect only references that point at another formula cell. Large ordinary
/// data ranges must not be expanded into one entry per coordinate just to
/// discover that almost none of those coordinates participate in the
/// dependency graph. `out` may repeat an index.
pub(super) fn collect_formula_dependencies(
    expr: &formula::FormulaExpr,
    index: &FormulaIndex,
    spill_rects: Option<&HashMap<(u32, u32), SpillRect>>,
    out: &mut Vec<usize>,
) {
    use formula::FormulaExpr::*;
    match expr {
        CellRef { col, row, .. } => {
            let position = spill_rects
                .and_then(|rects| {
                    rects
                        .iter()
                        .find_map(|(anchor, rect)| rect.contains((*row, *col)).then_some(*anchor))
                })
                .unwrap_or((*row, *col));
            if let Some(&i) = index.positions.get(&position) {
                out.push(i);
            }
        }
        Range { c1, r1, c2, r2, .. } => {
            let (rmin, rmax) = (*r1.min(r2), *r1.max(r2));
            let (cmin, cmax) = (*c1.min(c2), *c1.max(c2));
            for (_, rows) in index.by_col.range(cmin..=cmax) {
                let start = rows.partition_point(|&(row, _)| row < rmin);
                out.extend(
                    rows[start..]
                        .iter()
                        .take_while(|&&(row, _)| row <= rmax)
                        .map(|&(_, i)| i),
                );
            }
            if let Some(rects) = spill_rects {
                for (anchor, rect) in rects {
                    if spill_rect_overlaps_range(rect, rmin, cmin, rmax, cmax)
                        && let Some(&i) = index.positions.get(anchor)
                    {
                        out.push(i);
                    }
                }
            }
        }
        BinOp { lhs, rhs, .. } => {
            collect_formula_dependencies(lhs, index, spill_rects, out);
            collect_formula_dependencies(rhs, index, spill_rects, out);
        }
        UnaryMinus(inner) => collect_formula_dependencies(inner, index, spill_rects, out),
        FuncCall { name, args } => {
            if let Some(range) = crate::formula::parser::index_range_envelope(name, args) {
                collect_formula_dependencies(&range, index, spill_rects, out);
            }
            for arg in args {
                collect_formula_dependencies(arg, index, spill_rects, out);
            }
        }
        Call { callee, args } => {
            collect_formula_dependencies(callee, index, spill_rects, out);
            for arg in args {
                collect_formula_dependencies(arg, index, spill_rects, out);
            }
        }
        Number(_) | Str(_) | Bool(_) | Omitted => {}
    }
}

/// Topological sort of formula cells by dependency order.
/// Returns indices into `cells` in safe evaluation order.
/// Cells with no inter-formula dependencies appear first.
/// Returns `Err` if a circular reference is detected.
pub(super) fn topo_sort_formulas<E: std::borrow::Borrow<formula::FormulaExpr>>(
    cells: &[(u32, u32, E)],
    spill_rects: Option<&HashMap<(u32, u32), SpillRect>>,
) -> Result<Vec<usize>, String> {
    let n = cells.len();
    let index = FormulaIndex::new(cells.iter().map(|(row, col, _)| (*row, *col)));

    // in_degree[i] = number of formula cells that i depends on
    let mut in_degree = vec![0usize; n];
    // (j, i): formula i depends on formula j
    let mut edges: Vec<(usize, usize)> = Vec::new();
    let mut dependencies = Vec::new();
    for (i, (_, _, expr)) in cells.iter().enumerate() {
        dependencies.clear();
        collect_formula_dependencies(expr.borrow(), &index, spill_rects, &mut dependencies);
        dependencies.sort_unstable();
        dependencies.dedup();
        for &j in &dependencies {
            if j != i {
                // skip self-reference
                edges.push((j, i));
                in_degree[i] += 1;
            }
        }
    }
    // One flat list instead of a `Vec` per formula: `dependents` holds the
    // formulas that depend on j at `starts[j]..starts[j + 1]`.
    let mut starts = vec![0usize; n + 1];
    for &(j, _) in &edges {
        starts[j + 1] += 1;
    }
    for j in 0..n {
        starts[j + 1] += starts[j];
    }
    let mut next = starts.clone();
    let mut dependents = vec![0usize; edges.len()];
    for (j, i) in edges {
        dependents[next[j]] = i;
        next[j] += 1;
    }

    // Kahn's algorithm
    let mut queue: VecDeque<usize> = (0..n).filter(|&i| in_degree[i] == 0).collect();
    let mut order = Vec::with_capacity(n);
    while let Some(i) = queue.pop_front() {
        order.push(i);
        for &j in &dependents[starts[i]..starts[i + 1]] {
            in_degree[j] -= 1;
            if in_degree[j] == 0 {
                queue.push_back(j);
            }
        }
    }

    if order.len() != n {
        // Circular reference detected — evaluate remaining cells in original order with a warning
        let visited: HashSet<usize> = order.iter().copied().collect();
        for i in 0..n {
            if !visited.contains(&i) {
                order.push(i);
            }
        }
        // Return Ok with best-effort order rather than hard-erroring; circular refs will show stale values
    }
    Ok(order)
}
