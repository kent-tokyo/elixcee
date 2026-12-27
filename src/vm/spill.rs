//! Spill shape analysis for dynamic-array formulas.

use super::*;

pub(super) fn spill_rect_overlaps_range(
    rect: &SpillRect,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
) -> bool {
    if rect.shape.is_empty() {
        return false;
    }
    let rect_r2 = rect.origin_row as u64 + rect.shape.rows as u64 - 1;
    let rect_c2 = rect.origin_col as u64 + rect.shape.cols as u64 - 1;
    rect.origin_row as u64 <= r2 as u64
        && r1 as u64 <= rect_r2
        && rect.origin_col as u64 <= c2 as u64
        && c1 as u64 <= rect_c2
}

/// Recover the worksheet shape of formula-engine arrays whose legacy value
/// representation is intentionally flat. The evaluator already emits values
/// in row-major order; this helper supplies the missing footprint metadata at
/// the VM boundary without changing VBA `Variant::Array` semantics.
/// Value of a dynamic-array function's source argument, for spill-shape
/// planning. A bare range is not a scalar expression, so `evaluate` rejects
/// it; read it row-major from the host sheet instead. Without this every
/// range-sourced UNIQUE/SORT/TAKE/DROP/CHOOSECOLS/... fell back to the
/// single-row shape and spilled a 2-D result across one row.
pub(super) fn spill_source_value(expr: &formula::FormulaExpr, cells: &CellMap) -> Option<Variant> {
    match expr {
        formula::FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet: None,
            ..
        } => {
            let (rmin, rmax) = (*r1.min(r2), *r1.max(r2));
            let (cmin, cmax) = (*c1.min(c2), *c1.max(c2));
            let count = (rmax - rmin + 1) as u64 * (cmax - cmin + 1) as u64;
            if count > 1_000_000 {
                return None;
            }
            let mut values = Vec::with_capacity(count as usize);
            for row in rmin..=rmax {
                for col in cmin..=cmax {
                    values.push(
                        cells
                            .get(&(row, col))
                            .map_or(Variant::Empty, |cell| cell.value.clone()),
                    );
                }
            }
            Some(Variant::Array(values.into()))
        }
        _ => formula::evaluate(expr, cells).ok(),
    }
}

pub(super) fn formula_spill_shape(
    expr: &formula::FormulaExpr,
    cells: &CellMap,
    value: &Variant,
) -> Option<ArrayShape> {
    use formula::FormulaExpr;

    let fallback = value.array_shape()?;
    if let formula::FormulaExpr::Range { c1, r1, c2, r2, .. } = expr {
        let rows = (r2.max(r1) - r2.min(r1) + 1) as usize;
        let cols = (c2.max(c1) - c2.min(c1) + 1) as usize;
        let shape = ArrayShape::new(rows, cols);
        return (shape.cell_count() == value_len(value)).then_some(shape);
    }
    // The shape of an array operand, when it holds the same number of cells
    // as the result (element-wise operators, MAP, SCAN, IF).
    let operand_shape = |operand: Option<&FormulaExpr>| -> Option<ArrayShape> {
        let operand = operand?;
        let operand_value = spill_source_value(operand, cells)?;
        if value_len(&operand_value) != value_len(value) {
            return None;
        }
        formula_spill_shape(operand, cells, &operand_value).or_else(|| operand_value.array_shape())
    };
    let (name, args) = match expr {
        FormulaExpr::FuncCall { name, args } => (name, args),
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            return operand_shape(Some(lhs))
                .or_else(|| operand_shape(Some(rhs)))
                .or(Some(fallback));
        }
        FormulaExpr::UnaryMinus(inner) => return operand_shape(Some(inner)).or(Some(fallback)),
        _ => return Some(fallback),
    };
    let name = name.to_ascii_uppercase();
    let dimension = |arg: Option<&FormulaExpr>, default: usize| -> Option<usize> {
        let Some(arg) = arg else { return Some(default) };
        match formula::evaluate(arg, cells).ok()? {
            Variant::Integer(v) if v >= 0 => Some(v as usize),
            Variant::Float(v) if v.is_finite() && v >= 0.0 => Some(v as usize),
            _ => None,
        }
    };
    let exact = |rows: usize, cols: usize| {
        let shape = ArrayShape::new(rows, cols);
        (shape.cell_count() == value_len(value)).then_some(shape)
    };

    match name.as_str() {
        "SEQUENCE" | "RANDARRAY" | "MAKEARRAY" => {
            let rows = dimension(args.first(), 1)?.max(1);
            let cols = dimension(args.get(1), 1)?.max(1);
            exact(rows, cols).or(Some(fallback))
        }
        "FREQUENCY" => {
            let bins = match args.get(1)? {
                FormulaExpr::Range { c1, r1, c2, r2, .. } => {
                    (c2.max(c1) - c2.min(c1) + 1) as usize * (r2.max(r1) - r2.min(r1) + 1) as usize
                }
                expr => formula::evaluate(expr, cells)
                    .ok()
                    .map(|value| value_len(&value))
                    .unwrap_or(0),
            };
            exact(bins.saturating_add(1), 1).or(Some(fallback))
        }
        "MODE.MULT" => exact(value_len(value), 1).or(Some(fallback)),
        "LINEST" | "LOGEST" => {
            let x_cols = match args.get(1) {
                Some(FormulaExpr::Range { c1, c2, .. }) => (c2.max(c1) - c2.min(c1) + 1) as usize,
                Some(expr) => formula::evaluate(expr, cells)
                    .ok()
                    .and_then(|value| {
                        formula_spill_shape(expr, cells, &value).or_else(|| value.array_shape())
                    })
                    .map_or(1, |shape| shape.cols),
                None => 1,
            };
            let constant = args
                .get(2)
                .and_then(|arg| formula::evaluate(arg, cells).ok())
                .is_none_or(|value| is_truthy(&value));
            let width = x_cols.saturating_add(usize::from(constant));
            let rows = if args
                .get(3)
                .and_then(|arg| formula::evaluate(arg, cells).ok())
                .is_some_and(|value| is_truthy(&value))
            {
                5
            } else {
                1
            };
            exact(rows, width).or(Some(fallback))
        }
        "TREND" | "GROWTH" => {
            let given = |index: usize| {
                args.get(index)
                    .filter(|arg| !matches!(arg, FormulaExpr::Omitted))
            };
            let known_x_cols = match given(1) {
                Some(FormulaExpr::Range { c1, c2, .. }) => (c2.max(c1) - c2.min(c1) + 1) as usize,
                _ => 1,
            };
            if known_x_cols > 1 {
                let new_x = args.get(2)?;
                if let FormulaExpr::Range { r1, r2, .. } = new_x {
                    let rows = (r2.max(r1) - r2.min(r1) + 1) as usize;
                    return exact(rows, 1).or(Some(fallback));
                }
                return Some(fallback);
            }
            // One x variable: the result has the shape of new_x, which
            // defaults to known_x, which defaults to known_y.
            let shape_source = given(2).or(given(1)).or(args.first())?;
            let (rows, cols) = formula::array_shape_for_expr(shape_source, cells, value_len(value));
            exact(rows, cols).or(Some(fallback))
        }
        "TRANSPOSE" => match args.first()? {
            FormulaExpr::Range { c1, r1, c2, r2, .. } => exact(
                (c2.max(c1) - c2.min(c1) + 1) as usize,
                (r2.max(r1) - r2.min(r1) + 1) as usize,
            )
            .or(Some(fallback)),
            inner => formula_spill_shape(inner, cells, value)
                .map(|shape| ArrayShape::new(shape.cols, shape.rows))
                .or(Some(fallback)),
        },
        "FILTER" => {
            let source = args.first()?;
            let source_shape = if let FormulaExpr::Range { c1, r1, c2, r2, .. } = source {
                ArrayShape::new(
                    (r2.max(r1) - r2.min(r1) + 1) as usize,
                    (c2.max(c1) - c2.min(c1) + 1) as usize,
                )
            } else {
                let source_value = spill_source_value(source, cells)?;
                formula_spill_shape(source, cells, &source_value)
                    .or_else(|| source_value.array_shape())?
            };
            let include = args
                .get(1)
                .and_then(|arg| formula::evaluate(arg, cells).ok());
            let include_len = include.as_ref().map(value_len).unwrap_or(0);
            let (include_rows, include_cols) =
                if let (Some(include_expr), Some(include)) = (args.get(1), include.as_ref()) {
                    let shape = formula_spill_shape(include_expr, cells, include)
                        .unwrap_or_else(|| ArrayShape::new(1, include_len));
                    (shape.rows, shape.cols)
                } else {
                    (1, include_len)
                };
            // the same test as FILTER itself: a column as tall as the data
            // picks rows, otherwise a row as wide as the data picks columns
            let row_include = include_len == source_shape.rows
                && ((include_rows == source_shape.rows && include_cols == 1)
                    || source_shape.cols == 1);
            let column_include = !row_include && include_len == source_shape.cols;
            let shape = if column_include {
                let count = match include {
                    Some(Variant::Array(values)) => {
                        values.iter().filter(|value| is_truthy(value)).count()
                    }
                    Some(value) if is_truthy(&value) => 1,
                    _ => 0,
                };
                ArrayShape::new(source_shape.rows, count)
            } else if source_shape.cols > 0 && value_len(value).is_multiple_of(source_shape.cols) {
                ArrayShape::new(value_len(value) / source_shape.cols, source_shape.cols)
            } else {
                fallback
            };
            exact(shape.rows, shape.cols).or(Some(fallback))
        }
        "INDEX" => {
            let source = args.first()?;
            let (rows, cols) = if let FormulaExpr::Range { c1, r1, c2, r2, .. } = source {
                (
                    (r2.max(r1) - r2.min(r1) + 1) as usize,
                    (c2.max(c1) - c2.min(c1) + 1) as usize,
                )
            } else {
                let source_value = spill_source_value(source, cells)
                    .or_else(|| formula::evaluate(source, cells).ok())?;
                match formula_spill_shape(source, cells, &source_value)
                    .or_else(|| source_value.array_shape())
                {
                    Some(shape) => (shape.rows, shape.cols),
                    None => formula::array_shape_for_expr(source, cells, value_len(&source_value)),
                }
            };
            let number = |arg: Option<&FormulaExpr>| -> Option<i64> {
                match formula::evaluate(arg?, cells).ok()? {
                    Variant::Integer(value) => Some(value),
                    Variant::Float(value) if value.is_finite() => Some(value as i64),
                    _ => None,
                }
            };
            let row = number(args.get(1))?;
            let col = if args.len() >= 3 {
                number(args.get(2))?
            } else {
                1
            };
            let shape = match (row, col) {
                (0, 0) => ArrayShape::new(rows, cols),
                (0, _) => ArrayShape::new(rows, 1),
                (_, 0) => ArrayShape::new(1, cols),
                _ => return Some(fallback),
            };
            exact(shape.rows, shape.cols).or(Some(fallback))
        }
        "TAKE" | "DROP" => {
            let source = args.first()?;
            let source_value = spill_source_value(source, cells)?;
            let source_shape = formula_spill_shape(source, cells, &source_value)
                .or_else(|| source_value.array_shape())?;
            let count = |arg: Option<&formula::FormulaExpr>, size: usize| -> Option<usize> {
                let arg = arg.filter(|arg| !matches!(arg, FormulaExpr::Omitted))?;
                let value = match formula::evaluate(arg, cells).ok()? {
                    Variant::Integer(value) => value,
                    Variant::Float(value) if value.is_finite() => value as i64,
                    _ => return None,
                };
                (value != 0).then_some((value.unsigned_abs() as usize).min(size))
            };
            let rows = match args.get(1) {
                Some(FormulaExpr::Omitted) => {
                    if name == "TAKE" {
                        source_shape.rows
                    } else {
                        0
                    }
                }
                arg => count(arg, source_shape.rows)?,
            };
            let cols = args
                .get(2)
                .and_then(|arg| count(Some(arg), source_shape.cols));
            let shape = if name == "TAKE" {
                ArrayShape::new(rows, cols.unwrap_or(source_shape.cols))
            } else {
                ArrayShape::new(
                    source_shape.rows.saturating_sub(rows),
                    cols.map_or(source_shape.cols, |cols| {
                        source_shape.cols.saturating_sub(cols)
                    }),
                )
            };
            exact(shape.rows, shape.cols).or(Some(fallback))
        }
        "UNIQUE" | "SORT" | "SORTBY" => {
            let source = args.first()?;
            let source_value = spill_source_value(source, cells)?;
            let source_shape = formula_spill_shape(source, cells, &source_value)
                .or_else(|| source_value.array_shape())?;
            if source_shape.rows <= 1 || source_shape.cols <= 1 {
                return if source_shape.cols == 1 {
                    exact(value_len(value), 1).or(Some(fallback))
                } else {
                    Some(fallback)
                };
            }
            if name == "UNIQUE" {
                // UNIQUE(array, [by_col], [exactly_once]), matching the evaluator.
                let by_col = args
                    .get(1)
                    .and_then(|arg| formula::evaluate(arg, cells).ok())
                    .is_some_and(|value| is_truthy(&value));
                let exactly_once = args
                    .get(2)
                    .and_then(|arg| formula::evaluate(arg, cells).ok())
                    .is_some_and(|value| is_truthy(&value));
                let outer = if by_col {
                    source_shape.cols
                } else {
                    source_shape.rows
                };
                let inner = if by_col {
                    source_shape.rows
                } else {
                    source_shape.cols
                };
                let source_values = match source_value {
                    Variant::Array(values) => values,
                    _ => return Some(fallback),
                };
                let mut groups: Vec<Vec<Variant>> = Vec::new();
                let mut counts: Vec<usize> = Vec::new();
                for index in 0..outer {
                    let group: Vec<Variant> = if by_col {
                        (0..inner)
                            .map(|offset| source_values[offset * source_shape.cols + index].clone())
                            .collect()
                    } else {
                        source_values[index * source_shape.cols..(index + 1) * source_shape.cols]
                            .to_vec()
                    };
                    if let Some(existing) = groups.iter().position(|candidate| {
                        candidate
                            .iter()
                            .zip(&group)
                            .all(|(left, right)| left == right)
                    }) {
                        counts[existing] += 1;
                    } else {
                        groups.push(group);
                        counts.push(1);
                    }
                }
                let count = groups
                    .iter()
                    .zip(&counts)
                    .filter(|(_, count)| !exactly_once || **count == 1)
                    .count();
                if by_col {
                    exact(source_shape.rows, count).or(Some(fallback))
                } else {
                    exact(count, source_shape.cols).or(Some(fallback))
                }
            } else {
                exact(source_shape.rows, source_shape.cols).or(Some(fallback))
            }
        }
        "MUNIT" => {
            let n = match formula::evaluate(args.first()?, cells).ok()? {
                Variant::Integer(value) if value > 0 => value as usize,
                Variant::Float(value) if value.is_finite() && value >= 1.0 => value as usize,
                _ => return Some(fallback),
            };
            exact(n, n).or(Some(fallback))
        }
        "CHOOSECOLS" | "CHOOSEROWS" => {
            let source = args.first()?;
            let source_value = spill_source_value(source, cells)?;
            let source_shape = formula_spill_shape(source, cells, &source_value)
                .or_else(|| source_value.array_shape())?;
            let mut count = 0usize;
            for arg in &args[1..] {
                let n = match formula::evaluate(arg, cells).ok()? {
                    Variant::Integer(value) => value,
                    Variant::Float(value) if value.is_finite() => value as i64,
                    _ => return Some(fallback),
                };
                let size = if name == "CHOOSECOLS" {
                    source_shape.cols
                } else {
                    source_shape.rows
                };
                let index = if n > 0 { n - 1 } else { size as i64 + n };
                if index < 0 || index >= size as i64 {
                    return Some(fallback);
                }
                count += 1;
            }
            let shape = if name == "CHOOSECOLS" {
                ArrayShape::new(source_shape.rows, count)
            } else {
                ArrayShape::new(count, source_shape.cols)
            };
            exact(shape.rows, shape.cols).or(Some(fallback))
        }
        "GROUPBY" => {
            let source = args.first()?;
            let group_cols = match source {
                FormulaExpr::Range { c1, c2, .. } => (c2.max(c1) - c2.min(c1) + 1) as usize,
                _ => {
                    let source_value = spill_source_value(source, cells)?;
                    formula_spill_shape(source, cells, &source_value)
                        .or_else(|| source_value.array_shape())?
                        .cols
                }
            };
            let values = args.get(1)?;
            let value_cols = match values {
                FormulaExpr::Range { c1, c2, .. } => (c2.max(c1) - c2.min(c1) + 1) as usize,
                _ => {
                    let value = formula::evaluate(values, cells).ok()?;
                    formula_spill_shape(values, cells, &value)
                        .or_else(|| value.array_shape())?
                        .cols
                }
            };
            let reducer_count = match args.get(2) {
                Some(FormulaExpr::FuncCall { name, args })
                    if name.eq_ignore_ascii_case("HSTACK") && !args.is_empty() =>
                {
                    args.len()
                }
                Some(_) => 1,
                None => return Some(fallback),
            };
            let width = group_cols.saturating_add(value_cols.saturating_mul(reducer_count));
            if width == 0 || !value_len(value).is_multiple_of(width) {
                Some(fallback)
            } else {
                exact(value_len(value) / width, width).or(Some(fallback))
            }
        }
        "PIVOTBY" => {
            let values_for_shape = |expr: &FormulaExpr| -> Option<Variant> {
                match expr {
                    FormulaExpr::Range { c1, r1, c2, r2, .. } => Some(Variant::Array(
                        (*r1..=*r2)
                            .flat_map(|row| {
                                (*c1..=*c2).map(move |col| {
                                    cells
                                        .get(&(row, col))
                                        .map_or(Variant::Empty, |cell| cell.value.clone())
                                })
                            })
                            .collect(),
                    )),
                    _ => formula::evaluate(expr, cells).ok(),
                }
            };
            let mut rows = values_for_shape(args.first()?)?;
            let mut cols = values_for_shape(args.get(1)?)?;
            let data = args.get(2).and_then(values_for_shape);
            let field_shape = |expr: &FormulaExpr, value: &Variant| -> Option<(usize, usize)> {
                if let FormulaExpr::Range { c1, r1, c2, r2, .. } = expr {
                    return Some((
                        (r2.max(r1) - r2.min(r1) + 1) as usize,
                        (c2.max(c1) - c2.min(c1) + 1) as usize,
                    ));
                }
                formula_spill_shape(expr, cells, value)
                    .or_else(|| value.array_shape())
                    .map(|shape| (shape.rows, shape.cols))
            };
            let distinct_count = |value: &Variant, width: usize| -> Option<usize> {
                let values = match value {
                    Variant::Array(values) => values,
                    _ => return Some(1),
                };
                if width == 0 || !values.len().is_multiple_of(width) {
                    return None;
                }
                let mut distinct = Vec::new();
                for key in values.chunks(width) {
                    if !distinct.iter().any(|candidate: &Vec<Variant>| {
                        candidate.iter().zip(key).all(|(left, right)| left == right)
                    }) {
                        distinct.push(key.to_vec());
                    }
                }
                Some(distinct.len())
            };
            let (_, row_width) = field_shape(args.first()?, &rows)?;
            let (_, col_width) = field_shape(args.get(1)?, &cols)?;
            let data_width_for_headers = match args.get(2)? {
                FormulaExpr::Range { c1, c2, .. } => (c2.max(c1) - c2.min(c1) + 1) as usize,
                _ => data
                    .as_ref()
                    .and_then(Variant::array_shape)
                    .map_or(1, |shape| shape.cols),
            };
            let field_headers = match args
                .get(4)
                .filter(|arg| !matches!(arg, FormulaExpr::Omitted))
                .and_then(|arg| formula::evaluate(arg, cells).ok())
            {
                None => 3,
                Some(Variant::Integer(value)) => value,
                Some(Variant::Float(value)) if value.is_finite() && value.fract() == 0.0 => {
                    value as i64
                }
                _ => return Some(fallback),
            };
            if !(0..=3).contains(&field_headers) {
                return Some(fallback);
            }
            let explicit_field_headers = args
                .get(4)
                .is_some_and(|arg| !matches!(arg, FormulaExpr::Omitted));
            let automatic_input_headers = !explicit_field_headers
                && data_width_for_headers > 0
                && matches!(
                    data.as_ref(),
                    Some(Variant::Array(values))
                        if values.len() > data_width_for_headers
                            && matches!(values.first(), Some(Variant::Str(_)))
                            && matches!(
                                values.get(data_width_for_headers),
                                Some(Variant::Integer(_) | Variant::Float(_))
                            )
                );
            let input_headers = if explicit_field_headers {
                matches!(field_headers, 1 | 3)
            } else {
                automatic_input_headers
            };
            if input_headers {
                let drop_header = |value: &mut Variant, width: usize| -> Option<()> {
                    let Variant::Array(values) = value else {
                        return None;
                    };
                    if width == 0 || values.len() < width {
                        return None;
                    }
                    values.drain(..width);
                    Some(())
                };
                drop_header(&mut rows, row_width)?;
                drop_header(&mut cols, col_width)?;
            }
            let row_count = distinct_count(&rows, row_width)?;
            let col_count = distinct_count(&cols, col_width)?;
            let data_shape = args.get(2).and_then(|arg| match arg {
                FormulaExpr::Range { c1, c2, .. } => Some((c2.max(c1) - c2.min(c1) + 1) as usize),
                _ => data.as_ref().and_then(|value| {
                    formula_spill_shape(arg, cells, value)
                        .or_else(|| value.array_shape())
                        .map(|shape| shape.cols)
                }),
            })?;
            let show_field_header_row = if explicit_field_headers {
                matches!(field_headers, 2 | 3)
            } else if automatic_input_headers {
                row_width > 1 || col_width > 1
            } else {
                true
            };
            // an omitted total depth means grand totals, as in Excel
            let number = |index: usize| -> Option<i64> {
                match args
                    .get(index)
                    .filter(|arg| !matches!(arg, FormulaExpr::Omitted))
                    .and_then(|arg| formula::evaluate(arg, cells).ok())
                {
                    Some(Variant::Integer(value)) => Some(value),
                    Some(Variant::Float(value)) if value.is_finite() && value.fract() == 0.0 => {
                        Some(value as i64)
                    }
                    None => Some(1),
                    _ => None,
                }
            };
            let row_total = number(5)?;
            let col_total = number(7)?;
            if !(-2..=2).contains(&row_total) || !(-2..=2).contains(&col_total) {
                return Some(fallback);
            }
            if row_total.unsigned_abs() >= 2 && row_width < 2 {
                return Some(fallback);
            }
            if col_total.unsigned_abs() >= 2 && col_width < 2 {
                return Some(fallback);
            }
            let reducer_vertical = matches!(
                args.get(3),
                Some(FormulaExpr::FuncCall { name, args })
                    if name.eq_ignore_ascii_case("VSTACK") && !args.is_empty()
            );
            let reducer_count = match args.get(3) {
                Some(FormulaExpr::FuncCall { name, args })
                    if (name.eq_ignore_ascii_case("HSTACK")
                        || name.eq_ignore_ascii_case("VSTACK"))
                        && !args.is_empty() =>
                {
                    args.len()
                }
                Some(_) => 1,
                None => return Some(fallback),
            };
            let output_value_width = if reducer_vertical {
                data_shape
            } else {
                data_shape.saturating_mul(reducer_count)
            };
            let col_subtotal_count = if col_total.unsigned_abs() >= 2 {
                let Variant::Array(values) = &cols else {
                    return Some(fallback);
                };
                let mut parents = Vec::new();
                for key in values.chunks(col_width) {
                    let parent = &key[..col_width - 1];
                    if !parents.iter().any(|candidate: &Vec<Variant>| {
                        candidate
                            .iter()
                            .zip(parent)
                            .all(|(left, right)| left == right)
                    }) {
                        parents.push(parent.to_vec());
                    }
                }
                parents.len()
            } else {
                0
            };
            let total_column = row_total != 0 || col_total != 0;
            let output_cols = row_width
                .saturating_add(
                    col_count
                        .saturating_add(col_subtotal_count)
                        .saturating_mul(output_value_width),
                )
                .saturating_add(usize::from(total_column).saturating_mul(output_value_width));
            let data_output_rows = if reducer_vertical {
                row_count.saturating_mul(reducer_count)
            } else {
                row_count
            };
            let row_subtotal_count = if row_total.unsigned_abs() >= 2 {
                let Variant::Array(values) = &rows else {
                    return Some(fallback);
                };
                let mut parents = Vec::new();
                for key in values.chunks(row_width) {
                    let parent = &key[..row_width - 1];
                    if !parents.iter().any(|candidate: &Vec<Variant>| {
                        candidate
                            .iter()
                            .zip(parent)
                            .all(|(left, right)| left == right)
                    }) {
                        parents.push(parent.to_vec());
                    }
                }
                parents.len()
            } else {
                0
            };
            let total_output_rows = if col_total != 0 {
                if reducer_vertical { reducer_count } else { 1 }
            } else {
                0
            };
            let output_rows = data_output_rows
                .saturating_add(row_subtotal_count.saturating_mul(if reducer_vertical {
                    reducer_count
                } else {
                    1
                }))
                .saturating_add(usize::from(show_field_header_row))
                .saturating_add(total_output_rows);
            exact(output_rows, output_cols).or(Some(fallback))
        }
        "TEXTSPLIT" => {
            let text = formula::evaluate(args.first()?, cells).ok()?;
            let text = spill_text_scalar(&text)?;
            let row_delimiters = args
                .get(2)
                .and_then(|arg| formula::evaluate(arg, cells).ok())
                .and_then(|value| spill_text_delimiters(&value))
                .filter(|delimiters| delimiters.iter().any(|delimiter| !delimiter.is_empty()));
            let ignore_empty = args
                .get(3)
                .and_then(|arg| formula::evaluate(arg, cells).ok())
                .is_some_and(|value| is_truthy(&value));
            let rows = row_delimiters.as_deref().map_or(1, |delimiters| {
                split_part_count(&text, delimiters, ignore_empty)
            });
            if rows == 0 || !value_len(value).is_multiple_of(rows) {
                Some(fallback)
            } else {
                exact(rows, value_len(value) / rows).or(Some(fallback))
            }
        }
        "TOCOL" => Some(ArrayShape::new(value_len(value), 1)),
        "TOROW" => Some(ArrayShape::new(1, value_len(value))),
        "WRAPCOLS" => {
            let rows = dimension(args.get(1), 0)?.max(1);
            exact(rows, value_len(value).div_ceil(rows)).or(Some(fallback))
        }
        "WRAPROWS" => {
            let cols = dimension(args.get(1), 0)?.max(1);
            exact(value_len(value).div_ceil(cols), cols).or(Some(fallback))
        }
        "VSTACK" | "HSTACK" => {
            let mut shapes = Vec::with_capacity(args.len());
            for arg in args {
                let arg_value = spill_source_value(arg, cells)?;
                let shape = formula_spill_shape(arg, cells, &arg_value)
                    .or_else(|| arg_value.array_shape())
                    .unwrap_or(ArrayShape::new(1, 1));
                shapes.push(shape);
            }
            let shape = if name == "VSTACK" {
                ArrayShape::new(
                    shapes.iter().map(|shape| shape.rows).sum(),
                    shapes.iter().map(|shape| shape.cols).max().unwrap_or(0),
                )
            } else {
                ArrayShape::new(
                    shapes.iter().map(|shape| shape.rows).max().unwrap_or(0),
                    shapes.iter().map(|shape| shape.cols).sum(),
                )
            };
            exact(shape.rows, shape.cols).or(Some(fallback))
        }
        "MAP" | "IF" | "IFERROR" | "IFNA" | "MINVERSE" => {
            operand_shape(args.first()).or(Some(fallback))
        }
        // rows of the first matrix by columns of the second
        "MMULT" => {
            let shape_of = |arg: Option<&FormulaExpr>| -> Option<ArrayShape> {
                let arg = arg?;
                let arg_value = spill_source_value(arg, cells)?;
                formula_spill_shape(arg, cells, &arg_value).or_else(|| arg_value.array_shape())
            };
            match (shape_of(args.first()), shape_of(args.get(1))) {
                (Some(a), Some(b)) if a.rows * b.cols == value_len(value) => {
                    Some(ArrayShape::new(a.rows, b.cols))
                }
                _ => Some(fallback),
            }
        }
        // EXPAND(array, rows, [columns]): an omitted size keeps the source's.
        "EXPAND" => {
            let source = args.first()?;
            let source_value = spill_source_value(source, cells)?;
            let source_shape = formula_spill_shape(source, cells, &source_value)
                .or_else(|| source_value.array_shape())?;
            let size = |arg: Option<&FormulaExpr>, default: usize| match arg {
                None | Some(FormulaExpr::Omitted) => Some(default),
                Some(arg) => match formula::evaluate(arg, cells).ok()? {
                    Variant::Integer(n) if n >= 1 => Some(n as usize),
                    Variant::Float(n) if n.is_finite() && n >= 1.0 => Some(n as usize),
                    _ => None,
                },
            };
            match (
                size(args.get(1), source_shape.rows),
                size(args.get(2), source_shape.cols),
            ) {
                (Some(rows), Some(cols)) if rows * cols == value_len(value) => {
                    Some(ArrayShape::new(rows, cols))
                }
                _ => Some(fallback),
            }
        }
        "LET" => formula::let_reference_body(args)
            .and_then(|body| operand_shape(Some(&body)))
            .or(Some(fallback)),
        "SCAN" => operand_shape(args.get(1)).or(Some(fallback)),
        "BYROW" => Some(ArrayShape::new(value_len(value), 1)),
        "BYCOL" => Some(ArrayShape::new(1, value_len(value))),
        _ => Some(fallback),
    }
}

pub(super) fn value_len(value: &Variant) -> usize {
    match value {
        Variant::Array(values) => values.len(),
        _ => 1,
    }
}

pub(super) fn spill_text_scalar(value: &Variant) -> Option<String> {
    match value {
        Variant::Str(value) => Some(value.clone().into()),
        Variant::Integer(value) => Some(value.to_string()),
        Variant::Float(value) if value.is_finite() => Some(value.to_string()),
        Variant::Boolean(value) => Some(if *value { "TRUE" } else { "FALSE" }.to_string()),
        Variant::Empty => Some(String::new()),
        _ => None,
    }
}

pub(super) fn spill_text_delimiters(value: &Variant) -> Option<Vec<String>> {
    match value {
        Variant::Array(values) => values.iter().map(spill_text_scalar).collect(),
        value => Some(vec![spill_text_scalar(value)?]),
    }
}

pub(super) fn split_part_count(text: &str, delimiters: &[String], ignore_empty: bool) -> usize {
    let mut start = 0usize;
    let mut parts = 0usize;
    loop {
        let next = delimiters
            .iter()
            .filter(|delimiter| !delimiter.is_empty())
            .filter_map(|delimiter| {
                text[start..]
                    .find(delimiter)
                    .map(|offset| (start + offset, delimiter.len()))
            })
            .min_by(|(left_pos, left_len), (right_pos, right_len)| {
                left_pos
                    .cmp(right_pos)
                    .then_with(|| right_len.cmp(left_len))
            });
        let Some((end, delimiter_len)) = next else {
            break;
        };
        if !ignore_empty || end > start {
            parts += 1;
        }
        start = end + delimiter_len;
    }
    if !ignore_empty || start < text.len() {
        parts += 1;
    }
    parts
}

/// `redim_preserve` for one dimension, resizing the array where it is so a
/// `ReDim Preserve` in a loop does not copy every element each time.
pub(super) fn redim_preserve_in_place(
    array: &mut VbaArray,
    new_bound: ArrayBound,
    max_elements: Option<usize>,
) -> Result<(), String> {
    if array.bounds[0].lower != new_bound.lower {
        return Err("Subscript out of range".to_string());
    }
    let len = new_bound.len();
    if len > elixcee_types::MAX_ARRAY_ELEMENTS as i64 {
        return Err("Out of memory".to_string());
    }
    let len = len as usize;
    if let Some(limit) = max_elements
        && len > limit
    {
        return Err(format!(
            "BUDGET: VBA array element limit exceeded ({len}; maximum is {limit})"
        ));
    }
    array.elements.resize(len, Variant::Empty);
    array.bounds[0] = new_bound;
    Ok(())
}

/// `ReDim Preserve arr(...)` on an array of the same rank as `new_bounds`.
/// Real VBA only allows the *last* dimension's *upper* bound to change under
/// `Preserve`; every other dimension (and the last one's lower bound) keeps
/// its existing value exactly, or there's no well-defined way to keep an
/// existing element at the same subscript it had before — that case is
/// Error 9, same family as every other array-shape mismatch this module
/// reports (not independently confirmed against a live Excel, but
/// internally consistent with this codebase's own established convention
/// for array-shape errors).
pub(super) fn redim_preserve(
    old: &VbaArray,
    new_bounds: &[ArrayBound],
) -> Result<VbaArray, String> {
    if new_bounds.is_empty() {
        // No real dimension to preserve into — surfaces the same
        // "at least one dimension" error `new_zeroed` itself would.
        return VbaArray::new_zeroed(new_bounds.to_vec());
    }
    let last = new_bounds.len() - 1;
    if old.bounds[last].lower != new_bounds[last].lower {
        return Err("Subscript out of range".to_string());
    }
    if old.bounds[..last] != new_bounds[..last] {
        return Err("Subscript out of range".to_string());
    }
    let mut new_arr = VbaArray::new_zeroed(new_bounds.to_vec())?;
    // Walk every index in `old`'s own shape (an odometer: the last
    // dimension advances fastest) and copy each element to the same
    // subscript in `new_arr`, if that subscript still exists there.
    let mut idx: Vec<i64> = old.bounds.iter().map(|b| b.lower).collect();
    if old.elements.is_empty() {
        return Ok(new_arr);
    }
    loop {
        if let (Ok(old_i), Ok(new_i)) = (old.linear_index(&idx), new_arr.linear_index(&idx)) {
            new_arr.elements[new_i] = old.elements[old_i].clone();
        }
        let mut d = idx.len();
        loop {
            if d == 0 {
                return Ok(new_arr);
            }
            d -= 1;
            idx[d] += 1;
            if idx[d] <= old.bounds[d].upper {
                break;
            }
            idx[d] = old.bounds[d].lower;
        }
    }
}

pub(super) fn vba_to_str(v: &Variant) -> String {
    match v {
        Variant::Str(s) => s.clone().into(),
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => f.to_string(),
        Variant::Currency(_) => v.to_string(),
        Variant::Boolean(b) => {
            if *b {
                "True".into()
            } else {
                "False".into()
            }
        }
        Variant::Date(s) => serial_to_display(*s),
        Variant::Error(e) => e.as_str().to_string(),
        // "Any expression that is Empty is also treated as a zero-length
        // string"; a lone Null concatenates the same way (the both-Null
        // case is decided earlier, in `null_rule`).
        Variant::Empty | Variant::Null => String::new(),
        Variant::Array(a) => a.iter().map(vba_to_str).collect::<Vec<_>>().join(", "),
        Variant::VbaArray(a) => a
            .elements
            .iter()
            .map(vba_to_str)
            .collect::<Vec<_>>()
            .join(", "),
        Variant::Record(_) => "[Record]".into(),
    }
}

pub(super) fn flat_nums(vals: &[Variant]) -> Vec<f64> {
    let mut out = vec![];
    for v in vals {
        match v {
            Variant::Array(a) => out.extend(a.iter().filter_map(|x| to_f64_excel(x).ok())),
            Variant::VbaArray(a) => {
                out.extend(a.elements.iter().filter_map(|x| to_f64_excel(x).ok()))
            }
            _ => {
                if let Ok(f) = to_f64_excel(v) {
                    out.push(f);
                }
            }
        }
    }
    out
}

/// [`flat_all`] without copying the values.
pub(super) fn flat_iter(vals: &[Variant]) -> impl Iterator<Item = &Variant> {
    vals.iter().flat_map(|v| match v {
        Variant::Array(a) => a.as_slice(),
        Variant::VbaArray(a) => a.elements.as_slice(),
        other => std::slice::from_ref(other),
    })
}

pub(super) fn flat_all(vals: &[Variant]) -> Vec<Variant> {
    vals.iter()
        .flat_map(|v| match v {
            Variant::Array(a) => a.clone(),
            Variant::VbaArray(a) => a.elements.clone().into(),
            other => vec![other.clone()].into(),
        })
        .collect()
}

/// `WorksheetFunction` members evaluated by `eval_wsf` itself; every other
/// name goes through the formula engine (`Vm::eval_worksheet_function`).
pub(super) const LEGACY_WSF: &[&str] = &[
    "abs",
    "average",
    "count",
    "counta",
    "countblank",
    "countif",
    "index",
    "log",
    "match",
    "max",
    "min",
    "power",
    "round",
    "sqrt",
    "sum",
    "sumif",
    "textjoin",
    "xlookup",
    "xmatch",
];
