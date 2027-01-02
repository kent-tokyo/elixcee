//! Lookup functions and criteria matching.

use super::*;

// ── Lookup ────────────────────────────────────────────────────────────────────

pub(super) type RangeFn = fn(&[FormulaExpr], &CellMap) -> Result<Variant, String>;

/// Calls a range-only function `f` with `args[table]` given as an array
/// constant: the constant is laid out in a private cell map at `A1` and
/// replaced by that range, and every other argument is pre-evaluated in the
/// caller's cells and passed as a literal, so `f` never reads the wrong map.
pub(super) fn with_materialized_table(
    args: &[FormulaExpr],
    table: usize,
    cells: &CellMap,
    f: RangeFn,
) -> Result<Variant, String> {
    let (rows, cols) = array_literal_shape(&args[table]).unwrap_or((1, 1));
    let values = match evaluate(&args[table], cells)? {
        Variant::Array(values) => values,
        scalar => vec![scalar].into(),
    };
    let mut local = CellMap::with_capacity(values.len());
    for (index, value) in values.into_iter().enumerate() {
        let (row, col) = (
            (index / cols.max(1)) as u32 + 1,
            (index % cols.max(1)) as u32 + 1,
        );
        local.insert(
            (row, col),
            CellContent {
                formula: None,
                value,
            },
        );
    }
    let mut rewritten = Vec::with_capacity(args.len());
    for (index, arg) in args.iter().enumerate() {
        if index == table {
            rewritten.push(FormulaExpr::Range {
                c1: 1,
                r1: 1,
                c2: cols.max(1) as u32,
                r2: rows.max(1) as u32,
                abs_c1: false,
                abs_r1: false,
                abs_c2: false,
                abs_r2: false,
                sheet: None,
            });
        } else {
            rewritten.push(variant_to_literal(evaluate(arg, cells)?)?);
        }
    }
    f(&rewritten, &local)
}

/// A scalar value back as a literal expression (see `with_materialized_table`).
pub(super) fn variant_to_literal(value: Variant) -> Result<FormulaExpr, String> {
    Ok(match value {
        Variant::Integer(n) => FormulaExpr::Number(n as f64),
        Variant::Float(f) => FormulaExpr::Number(f),
        Variant::Date(d) => FormulaExpr::Number(d as f64),
        Variant::Str(s) => FormulaExpr::Str(s.into()),
        Variant::Boolean(b) => FormulaExpr::Bool(b),
        Variant::Empty | Variant::Null => FormulaExpr::Omitted,
        Variant::Error(e) => FormulaExpr::FuncCall {
            name: e.as_str().to_string(),
            args: vec![],
        },
        _ => return Err("array arguments are not supported here".into()),
    })
}

pub(super) fn require_range(
    expr: &FormulaExpr,
    fname: &str,
) -> Result<(u32, u32, u32, u32), String> {
    match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => Ok((*c1, *r1, *c2, *r2)),
        _ => Err(format!("{}: table argument must be a range", fname)),
    }
}

pub(super) fn lookup_mode(value: &Variant) -> Result<i32, String> {
    let number = to_float(value)?;
    if !number.is_finite()
        || number.fract() != 0.0
        || number < i32::MIN as f64
        || number > i32::MAX as f64
    {
        return Err("lookup mode must be an integer".into());
    }
    Ok(number as i32)
}

/// Excel's approximate match: a binary search that assumes sorted data and
/// steps over cells of another type, so unsorted data still gives the same
/// answer as Excel rather than an error. Returns the last index whose value
/// does not sort `past` the key.
pub(crate) fn approximate_match(
    len: usize,
    value: impl Fn(usize) -> Variant,
    key: &Variant,
    past: Ordering,
) -> Option<usize> {
    let class = |v: &Variant| match v {
        Variant::Integer(_) | Variant::Float(_) | Variant::Date(_) => 0,
        Variant::Str(_) => 1,
        Variant::Boolean(_) => 2,
        _ => 3,
    };
    let (mut lo, mut hi) = (0, len);
    let mut best = None;
    while lo < hi {
        // Excel probes the lower of the two middle cells.
        let mid = lo + (hi - lo - 1) / 2;
        let comparable = (mid..hi).find(|&i| class(&value(i)) == class(key));
        match comparable {
            // A probe that hits the key ends the search, on the last of the
            // equal cells that follow it.
            Some(mut i) if operator_cmp(&value(i), key) == Ordering::Equal => {
                while i + 1 < len
                    && class(&value(i + 1)) == class(key)
                    && operator_cmp(&value(i + 1), key) == Ordering::Equal
                {
                    i += 1;
                }
                return Some(i);
            }
            Some(i) if operator_cmp(&value(i), key) != past => {
                best = Some(i);
                lo = i + 1;
            }
            _ => hi = mid,
        }
    }
    best
}

/// The fourth argument of VLOOKUP and HLOOKUP: whether the match is exact.
/// An error in it is the result.
fn lookup_exact(args: &[FormulaExpr], cells: &CellMap) -> Result<Result<bool, Variant>, String> {
    if args.len() < 4 {
        return Ok(Ok(false));
    }
    let value = evaluate(&args[3], cells)?;
    // Text in the cell the argument points at is not a logical.
    if matches!(value, Variant::Str(_)) && matches!(args[3], FormulaExpr::CellRef { .. }) {
        return Ok(Err(Variant::Error(ExcelError::Value)));
    }
    if let Variant::Error(_) = value {
        return Ok(Err(value));
    }
    Ok(Ok(!is_truthy(&value)))
}

pub(super) fn func_vlookup(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 4 {
        return Err("VLOOKUP requires 3 or 4 arguments".into());
    }
    if array_literal_shape(&args[1]).is_some() {
        return with_materialized_table(args, 1, cells, func_vlookup);
    }
    let key = evaluate(&args[0], cells)?;
    if let Variant::Error(_) = key {
        return Ok(key);
    }
    let (c1, r1, c2, r2) = require_range(&args[1], "VLOOKUP")?;
    let exact = match lookup_exact(args, cells)? {
        Ok(exact) => exact,
        Err(error) => return Ok(error),
    };
    let col_n = match evaluate(&args[2], cells)? {
        Variant::Error(_) => return Ok(Variant::Error(ExcelError::Ref)),
        // A fraction of a column or row number is dropped.
        value => match to_float(&value) {
            Ok(number) if number.is_finite() => number.floor() as i64,
            _ => return Ok(Variant::Error(ExcelError::Value)),
        },
    };
    let key = match key {
        // A blank lookup value is never found by an exact match, and is 0 in
        // an approximate one.
        Variant::Empty if exact => return Ok(Variant::Error(ExcelError::NA)),
        Variant::Empty => Variant::Integer(0),
        key => key,
    };
    // A missing key takes precedence over an out-of-bounds return index.
    let value_at = |row| {
        let ret_col = i64::from(c1) + col_n - 1;
        if col_n <= 0 {
            Variant::Error(ExcelError::Value)
        } else if ret_col > i64::from(c2) {
            Variant::Error(ExcelError::Ref)
        } else {
            cell_val(cells, row, ret_col as u32)
        }
    };

    if exact {
        let empty = Variant::Empty;
        let column = (r1.min(r2), c1, r1.max(r2), c1);
        if r1 <= r2
            && matches!(
                key,
                Variant::Str(_) | Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
            )
            && !matches!(&key, Variant::Str(pattern) if has_wildcard(pattern))
            && let Some(index) = range_cache::index(cells, column)
            && let Some(candidates) = index.candidates(&ParsedCriteria::Direct(key.clone()))
        {
            return Ok(candidates
                .iter()
                .map(|&offset| r1 + offset)
                .find(|&row| lookup_eq(cell_ref(cells, row, c1).unwrap_or(&empty), &key))
                .map_or(Variant::Error(ExcelError::NA), value_at));
        }
        for row in r1..=r2 {
            if lookup_eq(cell_ref(cells, row, c1).unwrap_or(&empty), &key) {
                return Ok(value_at(row));
            }
        }
        Ok(Variant::Error(ExcelError::NA))
    } else {
        let at = approximate_match(
            (r2 - r1 + 1) as usize,
            |i| cell_val(cells, r1 + i as u32, c1),
            &key,
            Ordering::Greater,
        );
        Ok(at
            .map(|i| value_at(r1 + i as u32))
            .unwrap_or(Variant::Error(ExcelError::NA)))
    }
}

pub(super) fn func_hlookup(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 4 {
        return Err("HLOOKUP requires 3 or 4 arguments".into());
    }
    if array_literal_shape(&args[1]).is_some() {
        return with_materialized_table(args, 1, cells, func_hlookup);
    }
    let key = evaluate(&args[0], cells)?;
    if let Variant::Error(_) = key {
        return Ok(key);
    }
    let (c1, r1, c2, r2) = require_range(&args[1], "HLOOKUP")?;
    let exact = match lookup_exact(args, cells)? {
        Ok(exact) => exact,
        Err(error) => return Ok(error),
    };
    let row_n = match evaluate(&args[2], cells)? {
        Variant::Error(_) => return Ok(Variant::Error(ExcelError::Ref)),
        // A fraction of a column or row number is dropped.
        value => match to_float(&value) {
            Ok(number) if number.is_finite() => number.floor() as i64,
            _ => return Ok(Variant::Error(ExcelError::Value)),
        },
    };
    let key = match key {
        Variant::Empty if exact => return Ok(Variant::Error(ExcelError::NA)),
        Variant::Empty => Variant::Integer(0),
        key => key,
    };
    let value_at = |col| {
        if row_n <= 0 {
            Variant::Error(ExcelError::Value)
        } else if row_n > i64::from(r2 - r1 + 1) {
            Variant::Error(ExcelError::Ref)
        } else {
            cell_val(cells, r1 + row_n as u32 - 1, col)
        }
    };

    if exact {
        for col in c1..=c2 {
            if lookup_eq(&cell_val(cells, r1, col), &key) {
                return Ok(value_at(col));
            }
        }
        Ok(Variant::Error(ExcelError::NA))
    } else {
        let at = approximate_match(
            (c2 - c1 + 1) as usize,
            |i| cell_val(cells, r1, c1 + i as u32),
            &key,
            Ordering::Greater,
        );
        Ok(at
            .map(|i| value_at(c1 + i as u32))
            .unwrap_or(Variant::Error(ExcelError::NA)))
    }
}

pub(super) fn func_index(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 4 {
        return Err("INDEX requires 2 to 4 arguments".into());
    }
    // `INDEX((A1:B2,D1:E2),r,c,n)` picks from the n-th area of a union.
    if let FormulaExpr::FuncCall { name, args: areas } = &args[0]
        && name == super::UNION_FN
    {
        let area = match args.get(3) {
            Some(arg) => to_float(&evaluate(arg, cells)?)?,
            None => 1.0,
        };
        let Some(area) = (area >= 1.0)
            .then(|| areas.get(area as usize - 1))
            .flatten()
        else {
            return Ok(Variant::Error(ExcelError::Ref));
        };
        let mut inner = args[..args.len().min(3)].to_vec();
        inner[0] = area.clone();
        return func_index(&inner, cells);
    }
    let range = require_range(&args[0], "INDEX").ok();
    let array_values = if range.is_none() {
        Some(flatten_array_vals(collect_values(&args[0], cells)?))
    } else {
        None
    };
    let (height, width) = if let Some((c1, r1, c2, r2)) = range.as_ref() {
        (i64::from(r2 - r1 + 1), i64::from(c2 - c1 + 1))
    } else {
        let values = array_values.as_ref().expect("array values are present");
        let (rows, cols) = array_shape_for_expr(&args[0], cells, values.len());
        (rows as i64, cols as i64)
    };
    let integer_index = |arg: &FormulaExpr| -> Result<i64, String> {
        match evaluate(arg, cells)? {
            Variant::Integer(value) => Ok(value),
            Variant::Float(value)
                if value.is_finite()
                    && value.fract() == 0.0
                    && value >= i64::MIN as f64
                    && value <= i64::MAX as f64 =>
            {
                Ok(value as i64)
            }
            _ => Err("INDEX row and column numbers must be integers".into()),
        }
    };
    let row_off = match integer_index(&args[1]) {
        Ok(value) => value,
        Err(_) => return Ok(Variant::Error(ExcelError::Value)),
    };
    let mut col_off = if args.len() >= 3 {
        match integer_index(&args[2]) {
            Ok(value) => value,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        1i64
    };
    // With one row, the only number picks the column.
    let mut row_off = row_off;
    if args.len() == 2 && height == 1 {
        (row_off, col_off) = (1, row_off);
    }
    if args.len() == 4 {
        let area_num = match integer_index(&args[3]) {
            Ok(value) => value,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        };
        // The parser has no union/reference-area AST yet.  Accept the
        // single-area reference form explicitly, but never silently select a
        // different area when a caller asks for one.
        if area_num != 1 {
            return Ok(Variant::Error(ExcelError::Ref));
        }
    }
    if row_off < 0 || col_off < 0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if row_off > height || col_off > width {
        return Ok(Variant::Error(ExcelError::Ref));
    }
    let picked = |offset: i64, size: i64| if offset == 0 { size as usize } else { 1 };
    if array_too_large(picked(row_off, height), picked(col_off, width)) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if row_off == 0 || col_off == 0 {
        let row_start = if row_off == 0 {
            0
        } else {
            row_off as usize - 1
        };
        let row_end = if row_off == 0 {
            height as usize
        } else {
            row_start + 1
        };
        let col_start = if col_off == 0 {
            0
        } else {
            col_off as usize - 1
        };
        let col_end = if col_off == 0 {
            width as usize
        } else {
            col_start + 1
        };
        let values = if let Some(source) = array_values {
            (row_start..row_end)
                .flat_map(|row| {
                    source[row * width as usize + col_start..row * width as usize + col_end]
                        .iter()
                        .cloned()
                })
                .collect()
        } else {
            let (c1, r1, _c2, _r2) = range.expect("range is present");
            (row_start..row_end)
                .flat_map(|row| {
                    (col_start..col_end)
                        .map(move |col| cell_val(cells, r1 + row as u32, c1 + col as u32))
                })
                .collect()
        };
        return Ok(Variant::Array(values));
    }
    if let Some(source) = array_values {
        Ok(source[(row_off as usize - 1) * width as usize + col_off as usize - 1].clone())
    } else {
        let (c1, r1, _c2, _r2) = range.expect("range is present");
        Ok(cell_val(
            cells,
            r1 + row_off as u32 - 1,
            c1 + col_off as u32 - 1,
        ))
    }
}

pub(super) fn func_match_fn(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("MATCH requires 2 or 3 arguments".into());
    }
    let key = evaluate(&args[0], cells)?;
    let lookup_shape = expression_shape(&args[1], cells)?;
    if lookup_shape.0 != 1 && lookup_shape.1 != 1 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    // An exact match stops at the first hit, so a range is not copied first.
    let area = RangeArea::of(&args[1]);
    let vals = match area {
        Some(_) => Vec::new(),
        None => collect_values(&args[1], cells)?,
    };
    let mtype = if args.len() == 3 {
        match evaluate(&args[2], cells)? {
            Variant::Integer(value) if matches!(value, -1..=1) => value as i32,
            Variant::Float(value)
                if value.is_finite() && value.fract() == 0.0 && matches!(value as i64, -1..=1) =>
            {
                value as i32
            }
            _ => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        1
    };

    let matches_exactly = |v: &Variant| match (&key, v) {
        (Variant::Str(pattern), Variant::Str(text))
            if pattern.contains('*') || pattern.contains('?') || pattern.contains('~') =>
        {
            wildcard_match(&text.to_uppercase(), &pattern.to_uppercase())
        }
        _ => lookup_eq(v, &key),
    };
    let found = |index: Option<usize>| {
        index
            .map(|i| Variant::Integer((i + 1) as i64))
            .unwrap_or(Variant::Error(ExcelError::NA))
    };
    if mtype == 0 {
        let wildcard = matches!(&key, Variant::Str(s) if s.contains(['*', '?', '~']));
        if !wildcard
            && matches!(
                key,
                Variant::Str(_) | Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
            )
            && let Some(area) = area
            && let Some(rect) = range_cache::area_of(&args[1])
            && let Some(index) = range_cache::index(cells, rect)
            && let Some(candidates) = index.candidates(&ParsedCriteria::Direct(key.clone()))
        {
            let first = candidates
                .iter()
                .map(|&offset| offset as usize)
                .find(|&i| matches_exactly(area.get(cells, i)));
            return Ok(found(first));
        }
        return Ok(found(match area {
            Some(area) => (0..area.len).find(|&i| matches_exactly(area.get(cells, i))),
            None => vals.iter().position(matches_exactly),
        }));
    }
    let vals = match area {
        Some(_) => collect_values(&args[1], cells)?,
        None => vals,
    };

    // With -1 Excel still finds a wildcard match, whatever the order.
    if mtype == -1
        && matches!(&key, Variant::Str(s) if s.contains(['*', '?']))
        && let Some(index) = vals.iter().position(matches_exactly)
    {
        return Ok(found(Some(index)));
    }
    let past = match mtype {
        1 => Ordering::Greater,
        _ => Ordering::Less,
    };
    // Descending search stops at once when the first item is the key, even
    // if the data turns out to be ascending.
    if mtype == -1 && vals.first().is_some_and(|v| variant_eq(v, &key)) {
        return Ok(found(Some(0)));
    }
    // A descending list that starts below the key holds no value at least
    // as large.
    if mtype == -1
        && vals.first().is_some_and(|first| {
            matches!(
                (first, &key),
                (
                    Variant::Integer(_) | Variant::Float(_),
                    Variant::Integer(_) | Variant::Float(_)
                )
            ) && operator_cmp(first, &key) == Ordering::Less
        })
    {
        return Ok(found(None));
    }
    Ok(found(approximate_match(
        vals.len(),
        |i| vals[i].clone(),
        &key,
        past,
    )))
}

pub(super) fn pivot_reference_bounds(expr: &FormulaExpr) -> Option<(u32, u32, u32, u32)> {
    match expr {
        FormulaExpr::CellRef {
            col,
            row,
            sheet: None,
            ..
        } => Some((*row, *col, *row, *col)),
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet: None,
            ..
        } => Some((*r1, *c1, *r2, *c2)),
        _ => None,
    }
}

pub(super) fn pivot_item_matches(actual: &Variant, wanted: &Variant) -> bool {
    match (actual, wanted) {
        (Variant::Str(left), Variant::Str(right)) => left.eq_ignore_ascii_case(right),
        _ => variant_eq(actual, wanted),
    }
}

pub(super) fn pivot_data_header_matches(actual: &str, wanted: &str) -> bool {
    let actual = actual.trim().to_ascii_lowercase();
    let wanted = wanted.trim().to_ascii_lowercase();
    if actual == wanted {
        return true;
    }
    [
        "sum of ",
        "count of ",
        "average of ",
        "min of ",
        "max of ",
        "product of ",
    ]
    .iter()
    .any(|prefix| {
        actual
            .strip_prefix(prefix)
            .is_some_and(|name| name == wanted)
    })
}

/// Resolve a bounded worksheet-rendered PivotTable without reading external
/// connections or inventing cache records. The supported shape has a header
/// row containing the value field, field labels with row/column items, and an
/// optional `Grand Total` row. Unrecognized PivotTable layouts fail closed.
pub(super) fn func_getpivotdata(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 254 || !(args.len() - 2).is_multiple_of(2) {
        return Err("GETPIVOTDATA requires 2 to 254 arguments with field/item pairs".into());
    }
    let data_field = match evaluate(&args[0], cells)? {
        Variant::Str(value) if !value.trim().is_empty() => value,
        _ => return Ok(Variant::Error(ExcelError::Value)),
    };
    let Some((anchor_row, anchor_col, _, _)) = pivot_reference_bounds(&args[1]) else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let max_row = anchor_row.saturating_add(255);
    let max_col = anchor_col.saturating_add(63);
    let header_row = anchor_row;
    let data_col = (anchor_col..=max_col).find(|col| {
        matches!(
            cells.get(&(header_row, *col)).map(|cell| &cell.value),
            Some(Variant::Str(value)) if pivot_data_header_matches(value, &data_field)
        )
    });
    let Some(data_col) = data_col else {
        return Ok(Variant::Error(ExcelError::Ref));
    };

    let mut target_row = None;
    let mut target_col = Some(data_col);
    for pair in args[2..].as_chunks::<2>().0 {
        let field = match evaluate(&pair[0], cells)? {
            Variant::Str(value) if !value.trim().is_empty() => value,
            _ => return Ok(Variant::Error(ExcelError::Value)),
        };
        let item = evaluate(&pair[1], cells)?;
        let field_position = (anchor_row..=max_row)
            .flat_map(|row| (anchor_col..=max_col).map(move |col| (row, col)))
            .find(|(row, col)| {
                matches!(
                    cells.get(&(*row, *col)).map(|cell| &cell.value),
                    Some(Variant::Str(value)) if value.eq_ignore_ascii_case(&field)
                )
            });
        let Some((field_row, field_col)) = field_position else {
            return Ok(Variant::Error(ExcelError::Ref));
        };

        let row_match = (field_row.saturating_add(1)..=max_row).find(|row| {
            cells
                .get(&(*row, field_col))
                .is_some_and(|cell| pivot_item_matches(&cell.value, &item))
        });
        let col_match = (field_col.saturating_add(1)..=max_col).find(|col| {
            cells
                .get(&(field_row, *col))
                .is_some_and(|cell| pivot_item_matches(&cell.value, &item))
        });
        if row_match.is_none() && col_match.is_none() {
            return Ok(Variant::Error(ExcelError::Ref));
        }
        if let Some(row) = row_match {
            if target_row.is_some_and(|existing| existing != row) {
                return Ok(Variant::Error(ExcelError::Ref));
            }
            target_row = Some(row);
        }
        if let Some(col) = col_match {
            if target_col.is_some_and(|existing| existing != col && existing != data_col) {
                return Ok(Variant::Error(ExcelError::Ref));
            }
            target_col = Some(col);
        }
    }

    let grand_total_row = (header_row.saturating_add(1)..=max_row).find(|row| {
        cells.get(&(*row, anchor_col)).is_some_and(|cell| {
            matches!(&cell.value, Variant::Str(value) if value.eq_ignore_ascii_case("grand total"))
        })
    });
    let grand_total_col = (anchor_col..=max_col).find(|col| {
        matches!(
            cells.get(&(header_row, *col)).map(|cell| &cell.value),
            Some(Variant::Str(value)) if value.eq_ignore_ascii_case("grand total")
        )
    });
    let row = target_row
        .or(grand_total_row)
        .ok_or_else(|| "GETPIVOTDATA: Grand Total is not visible".to_string())?;
    let col = if target_col == Some(data_col) && target_row.is_none() {
        grand_total_col.unwrap_or(data_col)
    } else {
        target_col.unwrap_or(data_col)
    };
    Ok(cell_val(cells, row, col))
}

// ── Criteria matching (for COUNTIF / SUMIF / COUNTIFS / SUMIFS) ──────────────

/// COUNTIF-style criteria matching, for hosts outside the formula engine:
/// the criteria is parsed once for all the values.
pub(crate) fn criteria_matcher(criteria: &Variant) -> impl Fn(&Variant) -> bool {
    let parsed = parse_criteria(criteria);
    move |val| matches_parsed(val, &parsed)
}

pub(super) fn matches_criteria(val: &Variant, criteria: &Variant) -> bool {
    matches_parsed(val, &parse_db_criteria(criteria))
}

/// Database (DSUM / Advanced Filter) criteria matching: plain text means
/// "begins with", everything else follows the COUNTIF rules.
pub(crate) fn database_criteria_matches(val: &Variant, criteria: &Variant) -> bool {
    matches_criteria(val, criteria)
}

/// A database criteria cell: plain text means "begins with" ("a" matches
/// "apple"); anything else follows the COUNTIF rules.
pub(super) fn parse_db_criteria(criteria: &Variant) -> ParsedCriteria {
    if let Variant::Str(text) = criteria
        && !text.is_empty()
        && !text.starts_with(['=', '<', '>'])
        && text.parse::<f64>().is_err()
    {
        return parse_criteria(&Variant::Str(format!("{text}*").into()));
    }
    parse_criteria(criteria)
}

pub(crate) fn wildcard_match(text: &str, pattern: &str) -> bool {
    if pattern.contains('~') {
        return wildcard_match_escaped(text, pattern);
    }
    // Fast path: patterns without '?' cover ~90% of real-world Excel wildcards.
    // Split on '*' and match segments without any Vec allocation.
    if !pattern.contains('?') {
        let parts: Vec<&str> = pattern.split('*').collect();
        // All '*' — match anything
        if parts.iter().all(|p| p.is_empty()) {
            return true;
        }
        let first = parts[0];
        let last = *parts.last().unwrap();
        // Prefix check
        if !first.is_empty() && (text.len() < first.len() || &text[..first.len()] != first) {
            return false;
        }
        // Suffix check
        if !last.is_empty() {
            if text.len() < last.len() || &text[text.len() - last.len()..] != last {
                return false;
            }
            // Prefix and suffix must not overlap
            if !first.is_empty() && first.len() + last.len() > text.len() {
                return false;
            }
        }
        // Middle segments: scan left-to-right (O(n·m) worst case but no allocation)
        let start = first.len();
        let end = text.len() - if last.is_empty() { 0 } else { last.len() };
        let mut pos = start;
        let inner = &parts[1..parts.len() - 1];
        for &mid in inner {
            if mid.is_empty() {
                continue;
            }
            match text[pos..end].find(mid) {
                Some(i) => pos += i + mid.len(),
                None => return false,
            }
        }
        return true;
    }
    // Full DP for patterns containing '?' — O(|text|×|pattern|), no exponential recursion.
    let t: Vec<char> = text.chars().collect();
    let p: Vec<char> = pattern.chars().collect();
    let (n, m) = (t.len(), p.len());
    let mut dp = vec![vec![false; m + 1]; n + 1];
    dp[0][0] = true;
    for j in 1..=m {
        if p[j - 1] == '*' {
            dp[0][j] = dp[0][j - 1];
        }
    }
    for i in 1..=n {
        for j in 1..=m {
            dp[i][j] = match p[j - 1] {
                '*' => dp[i - 1][j] || dp[i][j - 1],
                '?' => dp[i - 1][j - 1],
                c => dp[i - 1][j - 1] && t[i - 1] == c,
            };
        }
    }
    dp[n][m]
}

/// Excel wildcard matching with `~` escapes (`~*`, `~?`, and `~~`).
/// Patterns containing an escape use this bounded DP path; the common
/// unescaped path above keeps its allocation-light fast path.
pub(super) fn wildcard_match_escaped(text: &str, pattern: &str) -> bool {
    let tokens: Vec<(char, bool)> = {
        let mut tokens = Vec::new();
        let mut chars = pattern.chars();
        while let Some(c) = chars.next() {
            if c == '~' {
                tokens.push((chars.next().unwrap_or('~'), true));
            } else {
                tokens.push((c, false));
            }
        }
        tokens
    };
    let text: Vec<char> = text.chars().collect();
    let (n, m) = (text.len(), tokens.len());
    let mut dp = vec![vec![false; m + 1]; n + 1];
    dp[0][0] = true;
    for j in 1..=m {
        if tokens[j - 1] == ('*', false) {
            dp[0][j] = dp[0][j - 1];
        }
    }
    for i in 1..=n {
        for j in 1..=m {
            let (token, escaped) = tokens[j - 1];
            dp[i][j] = if !escaped && token == '*' {
                dp[i - 1][j] || dp[i][j - 1]
            } else if !escaped && token == '?' {
                dp[i - 1][j - 1]
            } else {
                dp[i - 1][j - 1] && text[i - 1] == token
            };
        }
    }
    dp[n][m]
}

/// How a wildcard pattern did against the start of a text.
pub(super) enum PrefixMatch {
    Yes,
    No,
    /// No match here nor at any later start: the text ran out after a `*`,
    /// and a later start only offers that `*` less text.
    Never,
}

/// Like wildcard_match but pattern only needs to match a prefix of text (for
/// SEARCH positioning). Needs no memory and no recursion.
pub(super) fn wildcard_match_prefix(text: &[char], pattern: &[char]) -> PrefixMatch {
    let (mut t, mut p) = (0, 0);
    // The pattern position after the last `*`, and where its run of text ends.
    let mut star: Option<(usize, usize)> = None;
    while p < pattern.len() {
        if pattern[p] == '*' {
            p += 1;
            star = Some((p, t));
        } else if t < text.len()
            && pattern[p] == '~'
            && matches!(pattern.get(p + 1), Some('*' | '?' | '~'))
            && pattern[p + 1] == text[t]
        {
            // `~*`, `~?` and `~~` stand for the character itself.
            t += 1;
            p += 2;
        } else if t < text.len()
            && (pattern[p] == '?' || (pattern[p] != '~' && pattern[p] == text[t]))
        {
            t += 1;
            p += 1;
        } else if let Some((after_star, end)) = star {
            if end >= text.len() {
                return PrefixMatch::Never;
            }
            star = Some((after_star, end + 1));
            t = end + 1;
            p = after_star;
        } else {
            return PrefixMatch::No;
        }
    }
    PrefixMatch::Yes
}

// ── ParsedCriteria — criteria parsed once, matched N times ───────────────────

#[derive(Clone, Copy)]
pub(super) enum CompOp {
    Gt,
    Ge,
    Lt,
    Le,
    Ne,
}

pub(super) enum ParsedCriteria {
    Direct(Variant),         // non-string Variant: exact match
    EqNum(Variant),          // "5" or "5.0": numeric equality
    EqStr(String),           // "abc": case-insensitive string equality
    NeStr(String),           // "<>abc": case-insensitive string inequality
    Wildcard(String),        // "a*b": wildcard (pre-uppercased)
    CompNum(CompOp, f64),    // ">5", ">=3": numeric comparison
    CompStr(CompOp, String), // ">b": case-insensitive text comparison
    NotWildcard(String),     // "<>a*"
    Blank,                   // "=": truly empty cells only
    NonBlank,                // "<>": anything that is not empty
    Never,                   // "<", ">=" and so on with nothing after
    CompBool(CompOp, bool),  // "<TRUE": booleans compare with booleans
}

pub(super) fn parse_criteria(crit: &Variant) -> ParsedCriteria {
    let s = match crit {
        Variant::Str(s) => s,
        other @ (Variant::Integer(_) | Variant::Float(_)) => {
            return ParsedCriteria::EqNum(other.clone());
        }
        other => return ParsedCriteria::Direct(other.clone()),
    };
    let (op, rest) = if let Some(r) = s.strip_prefix(">=") {
        (Some(CompOp::Ge), r)
    } else if let Some(r) = s.strip_prefix("<=") {
        (Some(CompOp::Le), r)
    } else if let Some(r) = s.strip_prefix("<>") {
        (Some(CompOp::Ne), r)
    } else if let Some(r) = s.strip_prefix('>') {
        (Some(CompOp::Gt), r)
    } else if let Some(r) = s.strip_prefix('<') {
        (Some(CompOp::Lt), r)
    } else if let Some(r) = s.strip_prefix('=') {
        // "=5", "=abc", "=a*"; a bare "=" matches blank cells
        (None, r)
    } else {
        (None, s.as_str())
    };
    if rest.is_empty() {
        match op {
            Some(CompOp::Ne) => return ParsedCriteria::NonBlank,
            Some(_) => return ParsedCriteria::Never,
            None if s.starts_with('=') => return ParsedCriteria::Blank,
            None => {}
        }
    }
    if let Some(op) = op
        && let Some(wanted) = match rest.to_ascii_uppercase().as_str() {
            "TRUE" => Some(true),
            "FALSE" => Some(false),
            _ => None,
        }
    {
        return ParsedCriteria::CompBool(op, wanted);
    }
    // "3%" in a criterion is the number 0.03.
    let number = |text: &str| match text.strip_suffix('%') {
        Some(percent) => percent.trim().parse::<f64>().map(|n| n / 100.0),
        None => text.parse::<f64>(),
    };
    match op {
        Some(CompOp::Ne) => {
            // "<>abc" → string inequality; "<>5" → numeric inequality
            if let Ok(n) = number(rest) {
                ParsedCriteria::CompNum(CompOp::Ne, n)
            } else {
                if rest.contains('*') || rest.contains('?') {
                    ParsedCriteria::NotWildcard(rest.to_uppercase())
                } else {
                    ParsedCriteria::NeStr(rest.to_string())
                }
            }
        }
        Some(op) => match number(rest) {
            Ok(n) => ParsedCriteria::CompNum(op, n),
            // ">b" compares text cells with the text, as Excel does
            Err(_) => ParsedCriteria::CompStr(op, rest.to_uppercase()),
        },
        None => {
            if rest.contains('*') || rest.contains('?') {
                ParsedCriteria::Wildcard(rest.to_uppercase())
            } else if let Ok(n) = number(rest) {
                ParsedCriteria::EqNum(as_integer_if_whole(n))
            } else {
                ParsedCriteria::EqStr(rest.to_string())
            }
        }
    }
}

pub(super) fn matches_parsed(val: &Variant, crit: &ParsedCriteria) -> bool {
    match crit {
        ParsedCriteria::Direct(Variant::Error(wanted)) => {
            matches!(val, Variant::Error(e) if e == wanted)
        }
        ParsedCriteria::Direct(Variant::Boolean(wanted)) => {
            matches!(val, Variant::Boolean(b) if b == wanted)
        }
        ParsedCriteria::Direct(v) => variant_eq(val, v),
        ParsedCriteria::Blank => matches!(val, Variant::Empty),
        ParsedCriteria::NonBlank => !matches!(val, Variant::Empty),
        ParsedCriteria::Never => false,
        ParsedCriteria::CompBool(op, wanted) => match val {
            // "<>TRUE" also counts every cell that is not a boolean.
            Variant::Boolean(b) => match op {
                CompOp::Gt => b > wanted,
                CompOp::Ge => b >= wanted,
                CompOp::Lt => b < wanted,
                CompOp::Le => b <= wanted,
                CompOp::Ne => b != wanted,
            },
            _ => matches!(op, CompOp::Ne),
        },
        ParsedCriteria::EqNum(v) => match val {
            Variant::Str(s) => s
                .trim()
                .parse::<f64>()
                .is_ok_and(|n| variant_eq(&Variant::Float(n), v)),
            _ => variant_eq(val, v),
        },
        ParsedCriteria::NotWildcard(p) => !wildcard_match(&to_str(val).to_uppercase(), p),
        ParsedCriteria::EqStr(s) => match val {
            Variant::Str(vs) => vs.eq_ignore_ascii_case(s),
            Variant::Empty => s.is_empty(),
            _ => to_str(val).eq_ignore_ascii_case(s),
        },
        ParsedCriteria::NeStr(s) => match val {
            Variant::Str(vs) => !vs.eq_ignore_ascii_case(s),
            Variant::Empty => !s.is_empty(),
            _ => !to_str(val).eq_ignore_ascii_case(s),
        },
        // Only text matches a pattern: `*` counts neither numbers nor blanks.
        ParsedCriteria::Wildcard(p) => {
            matches!(val, Variant::Str(_)) && wildcard_match(&to_str(val).to_uppercase(), p)
        }
        ParsedCriteria::CompNum(op, n) => {
            let number = match val {
                Variant::Date(d) => Some(*d as f64),
                value => as_f64(value),
            };
            match (op, number) {
                (CompOp::Ne, v) => v.is_none_or(|v| !num_eq(v, *n)),
                (_, None) => false,
                (CompOp::Gt, Some(v)) => num_cmp(v, *n) == Ordering::Greater,
                (CompOp::Ge, Some(v)) => num_cmp(v, *n) != Ordering::Less,
                (CompOp::Lt, Some(v)) => num_cmp(v, *n) == Ordering::Less,
                (CompOp::Le, Some(v)) => num_cmp(v, *n) != Ordering::Greater,
            }
        }
        ParsedCriteria::CompStr(op, text) => match val {
            Variant::Str(value) => {
                let value = value.to_uppercase();
                match op {
                    CompOp::Gt => value > *text,
                    CompOp::Ge => value >= *text,
                    CompOp::Lt => value < *text,
                    CompOp::Le => value <= *text,
                    CompOp::Ne => value != *text,
                }
            }
            _ => false,
        },
    }
}
