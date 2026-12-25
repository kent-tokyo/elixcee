//! TEXTSPLIT, TAKE/DROP, stacking and column/row selection.

use super::*;

// ── TEXTSPLIT ─────────────────────────────────────────────────────────────────

pub(super) fn func_textsplit(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(2..=6).contains(&args.len()) {
        return Err("TEXTSPLIT requires 2 to 6 arguments".into());
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let column_delims = textsplit_delimiters(&args[1], cells, true)?;
    // An empty third argument is commonly used as an explicit placeholder
    // for the optional row delimiter; treat it like an omitted delimiter.
    let row_delims = if let Some(arg) = args.get(2) {
        let delimiters = textsplit_delimiters(arg, cells, true)?;
        (!delimiters.is_empty()).then_some(delimiters)
    } else {
        None
    };
    if column_delims.is_empty() && row_delims.is_none() {
        return Err("TEXTSPLIT: at least one delimiter is required".into());
    }
    let ignore_empty = args.len() >= 4 && is_truthy(&evaluate(&args[3], cells)?);
    let case_insensitive = if args.len() >= 5 {
        let mode = to_float(&evaluate(&args[4], cells)?)?;
        if !mode.is_finite() || mode.fract() != 0.0 || !(0.0..=1.0).contains(&mode) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        mode == 1.0
    } else {
        false
    };
    let pad_with = if args.len() >= 6 {
        evaluate(&args[5], cells)?
    } else {
        Variant::Error(ExcelError::NA)
    };

    let split = |source: &str, delimiters: &[String]| -> Vec<String> {
        let search_source = if case_insensitive {
            source.to_lowercase()
        } else {
            source.to_string()
        };
        let mut parts = vec![];
        let mut start = 0usize;
        while start <= search_source.len() {
            let next = delimiters
                .iter()
                .filter_map(|delimiter| {
                    let search_delimiter = if case_insensitive {
                        delimiter.to_lowercase()
                    } else {
                        delimiter.clone()
                    };
                    search_source[start..]
                        .find(&search_delimiter)
                        .map(|relative| (start + relative, search_delimiter.len()))
                })
                .min_by(|(left_pos, left_len), (right_pos, right_len)| {
                    left_pos
                        .cmp(right_pos)
                        .then_with(|| right_len.cmp(left_len))
                });
            let Some((end, delimiter_len)) = next else {
                break;
            };
            let part = &source[start..end];
            if !ignore_empty || !part.is_empty() {
                parts.push(part.to_string());
            }
            start = end + delimiter_len;
        }
        let part = &source[start..];
        if !ignore_empty || !part.is_empty() {
            parts.push(part.to_string());
        }
        parts
    };

    let rows = row_delims
        .as_deref()
        .map_or_else(|| vec![text.clone()], |delimiters| split(&text, delimiters));
    let mut split_rows: Vec<Vec<String>> =
        rows.iter().map(|row| split(row, &column_delims)).collect();
    let width = split_rows.iter().map(Vec::len).max().unwrap_or(0);
    if array_too_large(split_rows.len(), width) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = vec![];
    for row in &mut split_rows {
        row.resize(width, to_str(&pad_with));
        result.extend(row.iter().map(|text| Variant::Str(text.into())));
    }
    Ok(wrap_array(result))
}

pub(super) fn textsplit_delimiters(
    expr: &FormulaExpr,
    cells: &CellMap,
    allow_empty_placeholder: bool,
) -> Result<Vec<String>, String> {
    let values = collect_values(expr, cells)?;
    let single_value = values.len() == 1;
    let mut delimiters = Vec::with_capacity(values.len());
    for value in values {
        let delimiter = to_str(&value);
        if delimiter.is_empty() {
            if allow_empty_placeholder && single_value {
                continue;
            }
            return Err("TEXTSPLIT: delimiter cannot be empty".into());
        }
        delimiters.push(delimiter);
    }
    if delimiters.is_empty() && !allow_empty_placeholder {
        return Err("TEXTSPLIT: column delimiter cannot be empty".into());
    }
    Ok(delimiters)
}

// ── TEXTBEFORE / TEXTAFTER ────────────────────────────────────────────────────

/// Collect byte offsets of every occurrence of `delim` in `haystack`.
pub(super) fn find_all_occurrences(haystack: &str, delim: &str) -> Vec<usize> {
    let mut positions = vec![];
    let mut start = 0;
    while let Some(p) = haystack[start..].find(delim) {
        positions.push(start + p);
        start += p + delim.len();
    }
    positions
}

pub(super) fn text_before_after(
    args: &[FormulaExpr],
    cells: &CellMap,
    before: bool,
    fname: &str,
) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err(format!("{} requires at least 2 arguments", fname));
    }
    let text = to_str(&evaluate(&args[0], cells)?);
    let delim = to_str(&evaluate(&args[1], cells)?);
    let instance_num: i64 = if args.len() >= 3 {
        let value = to_float(&evaluate(&args[2], cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        if value < i64::MIN as f64 || value > i64::MAX as f64 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value as i64
    } else {
        1
    };
    let case_insensitive = if args.len() >= 4 {
        let value = to_float(&evaluate(&args[3], cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value == 1.0
    } else {
        false
    };
    let match_end = if args.len() >= 5 {
        let value = to_float(&evaluate(&args[4], cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value == 1.0
    } else {
        false
    };

    // Excel treats an empty delimiter as an immediate boundary. This is
    // useful for explicitly selecting the first/last side of a string and
    // must not be confused with an invalid delimiter.
    if delim.is_empty() {
        let result = if before {
            if instance_num < 0 {
                text.clone()
            } else if instance_num > 0 {
                String::new()
            } else {
                return Ok(Variant::Error(ExcelError::Value));
            }
        } else if instance_num < 0 {
            String::new()
        } else if instance_num > 0 {
            text.clone()
        } else {
            return Ok(Variant::Error(ExcelError::Value));
        };
        return Ok(Variant::Str(result.into()));
    }

    let (search_text, search_delim) = if case_insensitive {
        (text.to_lowercase(), delim.to_lowercase())
    } else {
        (text.clone(), delim.clone())
    };

    let positions = find_all_occurrences(&search_text, &search_delim);
    let mut positions = positions;
    if match_end && positions.last().copied() != Some(text.len()) {
        positions.push(text.len());
    }

    // Resolve instance_num to an index
    let idx: Option<usize> = if instance_num > 0 {
        let n = (instance_num - 1) as usize;
        if n < positions.len() { Some(n) } else { None }
    } else if instance_num < 0 {
        let n = (-instance_num) as usize;
        if n <= positions.len() {
            Some(positions.len() - n)
        } else {
            None
        }
    } else {
        None // 0 is invalid
    };

    let not_found = || -> Result<Variant, String> {
        if args.len() >= 6 {
            Ok(evaluate(&args[5], cells)?)
        } else {
            Ok(Variant::Error(ExcelError::NA))
        }
    };

    match idx {
        None => not_found(),
        Some(i) => {
            let byte_pos = positions[i];
            if before {
                Ok(Variant::Str(text[..byte_pos].to_string().into()))
            } else if byte_pos == text.len() {
                Ok(Variant::Str(String::new().into()))
            } else {
                Ok(Variant::Str(
                    text[byte_pos + delim.len()..].to_string().into(),
                ))
            }
        }
    }
}

pub(super) fn func_textbefore(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    text_before_after(args, cells, true, "TEXTBEFORE")
}

pub(super) fn func_textafter(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    text_before_after(args, cells, false, "TEXTAFTER")
}

// ── VALUETOTEXT ───────────────────────────────────────────────────────────────

pub(super) fn func_valuetotext(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("VALUETOTEXT requires at least 1 argument".into());
    }
    let val = evaluate(&args[0], cells)?;
    let format = if args.len() >= 2 {
        to_float(&evaluate(&args[1], cells)?)? as i32
    } else {
        0
    };
    let s = match &val {
        Variant::Str(s) => {
            if format == 1 {
                format!("\"{}\"", s.replace('"', "\"\""))
            } else {
                s.clone().into()
            }
        }
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => format!("{}", f),
        Variant::Boolean(b) => {
            if *b {
                "TRUE".into()
            } else {
                "FALSE".into()
            }
        }
        Variant::Empty => String::new(),
        _ => to_str(&val),
    };
    Ok(Variant::Str(s.into()))
}

pub(super) fn arraytotext_atom(value: &Variant, format: i64) -> String {
    match value {
        Variant::Str(text) if format == 1 => format!("\"{}\"", text.replace('"', "\"\"")),
        Variant::Array(values) => values
            .iter()
            .map(|value| arraytotext_atom(value, format))
            .collect::<Vec<_>>()
            .join(","),
        _ => to_str(value),
    }
}

pub(super) fn func_arraytotext(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(1..=2).contains(&args.len()) {
        return Err("ARRAYTOTEXT requires 1 or 2 arguments".into());
    }
    let format = if let Some(arg) = args.get(1) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value as i64
    } else {
        0
    };
    let value = evaluate(&args[0], cells)?;
    if let Variant::Error(error) = value {
        return Ok(Variant::Error(error));
    }
    let text = match &value {
        Variant::Array(values) => {
            let body = values
                .iter()
                .map(|item| arraytotext_atom(item, format))
                .collect::<Vec<_>>()
                .join(if format == 1 { "," } else { ", " });
            if format == 1 {
                format!("{{{body}}}")
            } else {
                body
            }
        }
        _ => arraytotext_atom(&value, format),
    };
    Ok(Variant::Str(text.into()))
}

pub(super) fn func_single(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("SINGLE requires 1 argument".into());
    }
    match evaluate_operand(&args[0], cells)? {
        Variant::Array(values) => values
            .into_iter()
            .next()
            .ok_or_else(|| "SINGLE: empty array".into()),
        value => Ok(value),
    }
}

// ── ANCHORARRAY (`A1#`) ───────────────────────────────────────────────────────

thread_local! {
    pub(super) static ANCHOR_DEPTH: std::cell::Cell<u32> = const { std::cell::Cell::new(0) };
}

/// The formula at the anchor cell of a spill reference, positioned for the
/// current `cells` map (remapped during workbook recalculation).
pub(super) fn anchor_formula(args: &[FormulaExpr], cells: &CellMap) -> Option<FormulaExpr> {
    let [FormulaExpr::CellRef { row, col, .. }] = args else {
        return None;
    };
    let from_context = SHEET_OFFSETS.with(|context| {
        context
            .borrow()
            .as_ref()
            .map(|ctx| ctx.anchors.get(&(*row, *col)).cloned())
    });
    match from_context {
        Some(found) => found,
        None => {
            let text = cells.get(&(*row, *col))?.formula.as_deref()?;
            crate::formula::parse(text).ok()
        }
    }
}

pub(super) fn func_anchorarray(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(expr) = anchor_formula(args, cells) else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let depth = ANCHOR_DEPTH.with(|d| d.get());
    if depth >= 16 {
        return Ok(Variant::Error(ExcelError::Ref));
    }
    ANCHOR_DEPTH.with(|d| d.set(depth + 1));
    let result = evaluate(&expr, cells);
    ANCHOR_DEPTH.with(|d| d.set(depth));
    result
}

// ── TAKE / DROP ───────────────────────────────────────────────────────────────

pub(super) fn func_take(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("TAKE requires 2 or 3 arguments".into());
    }
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let value_len = vals.len();
    slice_array(
        vals,
        array_shape_for_expr(&args[0], cells, value_len),
        args,
        cells,
        true,
    )
}

pub(super) fn func_drop(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("DROP requires 2 or 3 arguments".into());
    }
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let value_len = vals.len();
    slice_array(
        vals,
        array_shape_for_expr(&args[0], cells, value_len),
        args,
        cells,
        false,
    )
}

pub(super) fn slice_array(
    values: Vec<Variant>,
    (rows, cols): (usize, usize),
    args: &[FormulaExpr],
    cells: &CellMap,
    take: bool,
) -> Result<Variant, String> {
    // an omitted count keeps the whole dimension
    let count = |arg: &FormulaExpr, size: usize| -> Result<(usize, usize), String> {
        if matches!(arg, FormulaExpr::Omitted) {
            return Ok((0, size));
        }
        let n = match evaluate(arg, cells)? {
            Variant::Integer(value) => value,
            Variant::Float(value)
                if value.is_finite()
                    && value.fract() == 0.0
                    && value >= i64::MIN as f64
                    && value <= i64::MAX as f64 =>
            {
                value as i64
            }
            _ => return Err("TAKE/DROP row or column count must be an integer".into()),
        };
        if n == 0 {
            return Err("TAKE/DROP row or column count cannot be zero".into());
        }
        let amount = n.unsigned_abs() as usize;
        let amount = amount.min(size);
        if take {
            Ok(if n > 0 {
                (0, amount)
            } else {
                (size.saturating_sub(amount), size)
            })
        } else {
            Ok(if n > 0 {
                (amount, size)
            } else {
                (0, size.saturating_sub(amount))
            })
        }
    };
    let (row_start, row_end) = count(&args[1], rows)?;
    let (col_start, col_end) = if let Some(arg) = args.get(2) {
        count(arg, cols)?
    } else {
        (0, cols)
    };
    let mut result = Vec::with_capacity((row_end - row_start) * (col_end - col_start));
    for row in row_start..row_end {
        for col in col_start..col_end {
            result.push(values[row * cols + col].clone());
        }
    }
    Ok(wrap_array(result))
}

// ── VSTACK / HSTACK ───────────────────────────────────────────────────────────

pub(super) fn func_vstack(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("VSTACK requires at least 1 argument".into());
    }
    let mut gathered = 0_usize;
    let parts: Vec<(Vec<Variant>, usize, usize)> = args
        .iter()
        .map(|arg| {
            let values = flatten_array_vals(collect_values(arg, cells)?);
            gathered = gathered.saturating_add(values.len());
            if array_too_large(gathered, 1) {
                return Err(array_limit_error("VSTACK/HSTACK"));
            }
            let (rows, cols) = array_shape_for_expr(arg, cells, values.len());
            Ok((values, rows, cols))
        })
        .collect::<Result<_, String>>()?;
    let width = parts.iter().map(|(_, _, cols)| *cols).max().unwrap_or(0);
    let height = parts.iter().map(|(_, rows, _)| *rows).sum();
    if array_too_large(height, width) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = Vec::new();
    for (values, rows, cols) in parts {
        for row in 0..rows {
            for col in 0..width {
                result.push(if col < cols {
                    values[row * cols + col].clone()
                } else {
                    Variant::Error(ExcelError::NA)
                });
            }
        }
    }
    Ok(wrap_array(result))
}

/// Shape of an operator's result; an operator that yields a single value (or
/// can't be evaluated) counts as one row.
pub(super) fn operator_shape(expr: &FormulaExpr, cells: &CellMap, value_len: usize) -> Shape {
    if references_another_sheet(expr) {
        return (1, value_len);
    }
    match evaluate_operand_with_shape(expr, cells) {
        Ok((Variant::Array(_), shape)) => shape,
        _ => (1, value_len),
    }
}

/// Returns the worksheet shape for the array forms whose legacy value is a
/// flat row-major vector. Unknown expressions intentionally fall back to one
/// row, preserving the historical evaluator contract.
pub(crate) fn array_shape_for_expr(
    expr: &FormulaExpr,
    cells: &CellMap,
    value_len: usize,
) -> (usize, usize) {
    if let Some(shape) = array_literal_shape(expr) {
        return shape;
    }
    match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => (
            (r1.max(r2) - r1.min(r2) + 1) as usize,
            (c1.max(c2) - c1.min(c2) + 1) as usize,
        ),
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("SEQUENCE") || name.eq_ignore_ascii_case("RANDARRAY") =>
        {
            let dimension = |arg: Option<&FormulaExpr>| {
                arg.and_then(|arg| evaluate(arg, cells).ok())
                    .and_then(|value| match value {
                        Variant::Integer(n) if n >= 0 => Some(n as usize),
                        Variant::Float(n) if n.is_finite() && n >= 0.0 => Some(n as usize),
                        _ => None,
                    })
                    .unwrap_or(1)
                    .max(1)
            };
            (dimension(args.first()), dimension(args.get(1)))
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("ANCHORARRAY") => {
            match anchor_formula(args, cells) {
                Some(inner) if ANCHOR_DEPTH.with(|d| d.get()) < 16 => {
                    ANCHOR_DEPTH.with(|d| d.set(d.get() + 1));
                    let shape = array_shape_for_expr(&inner, cells, value_len);
                    ANCHOR_DEPTH.with(|d| d.set(d.get() - 1));
                    shape
                }
                _ => (1, value_len.max(1)),
            }
        }
        // LINEST and LOGEST give two rows of coefficients, or five with
        // statistics.
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("LINEST") || name.eq_ignore_ascii_case("LOGEST") =>
        {
            let stats = args
                .get(3)
                .and_then(|arg| evaluate(arg, cells).ok())
                .is_some_and(|value| is_truthy(&value));
            let rows = if stats { 5 } else { 1 };
            (rows, (value_len / rows).max(1))
        }
        FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("BYROW") => {
            (value_len.max(1), 1)
        }
        FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("BYCOL") => {
            (1, value_len.max(1))
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("MUNIT") => {
            let n = args
                .first()
                .and_then(|arg| evaluate(arg, cells).ok())
                .and_then(|value| match value {
                    Variant::Integer(n) if n > 0 => Some(n as usize),
                    Variant::Float(n) if n.is_finite() && n.fract() == 0.0 && n > 0.0 => {
                        Some(n as usize)
                    }
                    _ => None,
                })
                .unwrap_or(1);
            (n, n)
        }
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("MMULT") && args.len() == 2 =>
        {
            let size = |arg| {
                let count = collect_values(arg, cells).map_or(0, |v| v.len());
                array_shape_for_expr(arg, cells, count)
            };
            (size(&args[0]).0, size(&args[1]).1)
        }
        FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("MINVERSE") => {
            let n = value_len.isqrt();
            (n, n)
        }
        FormulaExpr::FuncCall { name, args }
            if (name.eq_ignore_ascii_case("TREND") || name.eq_ignore_ascii_case("GROWTH"))
                && !args.is_empty() =>
        {
            // One result per new x, laid out like the new x values.
            let source = args
                .iter()
                .take(3)
                .rev()
                .find(|arg| !matches!(arg, FormulaExpr::Omitted))
                .unwrap_or(&args[0]);
            let (rows, cols) = array_shape_for_expr(source, cells, value_len);
            if rows * cols == value_len {
                (rows, cols)
            } else {
                (value_len, 1)
            }
        }
        FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("FREQUENCY") => {
            (value_len.max(1), 1)
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("VSTACK") => {
            let mut rows = 0usize;
            let mut cols = 0usize;
            for arg in args {
                let values = flatten_array_vals(collect_values(arg, cells).unwrap_or_default());
                let (arg_rows, arg_cols) = array_shape_for_expr(arg, cells, values.len());
                rows = rows.saturating_add(arg_rows);
                cols = cols.max(arg_cols);
            }
            (rows.max(1), cols.max(1))
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("HSTACK") => {
            let mut rows = 0usize;
            let mut cols = 0usize;
            for arg in args {
                let values = flatten_array_vals(collect_values(arg, cells).unwrap_or_default());
                let (arg_rows, arg_cols) = array_shape_for_expr(arg, cells, values.len());
                rows = rows.max(arg_rows);
                cols = cols.saturating_add(arg_cols);
            }
            (rows.max(1), cols.max(1))
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("TRANSPOSE") => {
            let Some(arg) = args.first() else {
                return (1, value_len);
            };
            let value = evaluate(arg, cells).ok();
            let (rows, cols) = array_shape_for_expr(
                arg,
                cells,
                value.as_ref().map_or(1, |v| match v {
                    Variant::Array(values) => values.len(),
                    _ => 1,
                }),
            );
            (cols, rows)
        }
        FormulaExpr::FuncCall { name, args }
            if matches!(name.to_ascii_uppercase().as_str(), "LINEST" | "LOGEST") =>
        {
            let known_x = args
                .get(1)
                .map(|arg| {
                    let values = collect_values(arg, cells).unwrap_or_default();
                    array_shape_for_expr(arg, cells, values.len()).1
                })
                .unwrap_or(1);
            let stats = args
                .get(3)
                .and_then(|arg| evaluate(arg, cells).ok())
                .is_some_and(|value| is_truthy(&value));
            (if stats { 5 } else { 1 }, known_x.saturating_add(1))
        }
        FormulaExpr::FuncCall { name, args }
            if matches!(name.to_ascii_uppercase().as_str(), "TREND" | "GROWTH") =>
        {
            args.get(2)
                .map(|arg| {
                    let values = collect_values(arg, cells).unwrap_or_default();
                    array_shape_for_expr(arg, cells, values.len())
                })
                .unwrap_or((1, 1))
        }
        FormulaExpr::UnaryMinus(inner) => array_shape_for_expr(inner, cells, value_len),
        FormulaExpr::BinOp { .. } => operator_shape(expr, cells, value_len),
        FormulaExpr::FuncCall { name, args } if name == "POWER" && args.len() == 2 => {
            operator_shape(expr, cells, value_len)
        }
        _ => (1, value_len),
    }
}

pub(super) fn func_hstack(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("HSTACK requires at least 1 argument".into());
    }
    let mut gathered = 0_usize;
    let parts: Vec<(Vec<Variant>, usize, usize)> = args
        .iter()
        .map(|arg| {
            let values = flatten_array_vals(collect_values(arg, cells)?);
            gathered = gathered.saturating_add(values.len());
            if array_too_large(gathered, 1) {
                return Err(array_limit_error("VSTACK/HSTACK"));
            }
            let (rows, cols) = array_shape_for_expr(arg, cells, values.len());
            Ok((values, rows, cols))
        })
        .collect::<Result<_, String>>()?;
    let two_dimensional = parts.iter().any(|(_, rows, _)| *rows > 1);
    let mut result = vec![];
    if two_dimensional {
        let height = parts.iter().map(|(_, rows, _)| *rows).max().unwrap_or(0);
        let width = parts.iter().map(|(_, _, cols)| *cols).sum();
        if array_too_large(height, width) {
            return Ok(Variant::Error(ExcelError::Num));
        }
        for row in 0..height {
            for (values, _, cols) in &parts {
                if row < values.len() / (*cols).max(1) {
                    result.extend(values[row * cols..(row + 1) * cols].iter().cloned());
                } else {
                    result.extend(std::iter::repeat_n(Variant::Error(ExcelError::NA), *cols));
                }
            }
        }
    } else {
        for (values, _, _) in parts {
            result.extend(values);
        }
    }
    Ok(wrap_array(result))
}

// ── CHOOSECOLS / CHOOSEROWS ───────────────────────────────────────────────────

pub(super) fn choose_elements(
    args: &[FormulaExpr],
    cells: &CellMap,
    fname: &str,
) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err(format!("{} requires at least 2 arguments", fname));
    }
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let value_len = vals.len();
    let (rows, cols) = array_shape_for_expr(&args[0], cells, value_len);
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
            _ => Err(format!("{} index must be an integer", fname)),
        }
    };
    if rows > 1 && cols > 1 {
        let mut indices = Vec::with_capacity(args.len() - 1);
        for arg in &args[1..] {
            let n = match integer_index(arg) {
                Ok(value) => value,
                Err(_) => return Ok(Variant::Error(ExcelError::Value)),
            };
            let size = if fname == "CHOOSECOLS" { cols } else { rows };
            let idx = if n > 0 { n - 1 } else { size as i64 + n };
            if idx < 0 || idx >= size as i64 {
                return Ok(Variant::Error(ExcelError::Value));
            }
            indices.push(idx as usize);
        }
        let other = if fname == "CHOOSECOLS" { rows } else { cols };
        if array_too_large(indices.len(), other) {
            return Ok(Variant::Error(ExcelError::Num));
        }
        let mut result = Vec::new();
        if fname == "CHOOSECOLS" {
            for row in 0..rows {
                for &col in &indices {
                    result.push(vals[row * cols + col].clone());
                }
            }
        } else {
            for &row in &indices {
                result.extend(vals[row * cols..(row + 1) * cols].iter().cloned());
            }
        }
        return Ok(wrap_array(result));
    }
    let len = vals.len() as i64;
    let mut result = vec![];
    for arg in &args[1..] {
        let n = match integer_index(arg) {
            Ok(value) => value,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        };
        let idx = if n > 0 { n - 1 } else { len + n };
        if idx < 0 || idx >= len {
            result.push(Variant::Error(ExcelError::Value));
        } else {
            result.push(vals[idx as usize].clone());
        }
    }
    Ok(wrap_array(result))
}

pub(super) fn func_choosecols(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    choose_elements(args, cells, "CHOOSECOLS")
}

pub(super) fn func_chooserows(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    choose_elements(args, cells, "CHOOSEROWS")
}

pub(super) fn func_expand(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 4 {
        return Err("EXPAND requires 2 to 4 arguments".into());
    }
    let values = flatten_array_vals(collect_values(&args[0], cells)?);
    let (source_rows, source_cols) = array_shape_for_expr(&args[0], cells, values.len());
    let integer_arg = |arg: &FormulaExpr, name: &str| -> Result<usize, String> {
        match evaluate(arg, cells)? {
            Variant::Integer(value) if value > 0 => Ok(value as usize),
            Variant::Float(value) if value.is_finite() && value.fract() == 0.0 && value > 0.0 => {
                Ok(value as usize)
            }
            _ => Err(format!("EXPAND {name} must be a positive integer")),
        }
    };
    let target_rows = integer_arg(&args[1], "rows")?;
    let target_cols = if let Some(columns) = args.get(2) {
        integer_arg(columns, "columns")?
    } else {
        source_cols
    };
    if target_rows < source_rows || target_cols < source_cols {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let pad = if let Some(pad_with) = args.get(3) {
        evaluate(pad_with, cells)?
    } else {
        Variant::Error(ExcelError::NA)
    };
    if target_rows.saturating_mul(target_cols) > MAX_ARRAY_ELEMENTS {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = Vec::with_capacity(target_rows.saturating_mul(target_cols));
    for row in 0..target_rows {
        for col in 0..target_cols {
            result.push(if row < source_rows && col < source_cols {
                values[row * source_cols + col].clone()
            } else {
                pad.clone()
            });
        }
    }
    Ok(wrap_array(result))
}

pub(super) fn func_trimrange(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 3 {
        return Err("TRIMRANGE requires 1 to 3 arguments".into());
    }
    let values = flatten_array_vals(collect_values(&args[0], cells)?);
    let (rows, cols) = array_shape_for_expr(&args[0], cells, values.len());
    if rows == 0 || cols == 0 || values.len() != rows.saturating_mul(cols) {
        return Ok(Variant::Empty);
    }
    let trim_mode = |arg: Option<&FormulaExpr>, name: &str| -> Result<u8, String> {
        let value = if let Some(arg) = arg {
            to_float(&evaluate(arg, cells)?)?
        } else {
            3.0
        };
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=3.0).contains(&value) {
            return Err(format!("TRIMRANGE {name} must be an integer from 0 to 3"));
        }
        Ok(value as u8)
    };
    let row_mode = trim_mode(args.get(1), "trim_rows")?;
    let col_mode = trim_mode(args.get(2), "trim_cols")?;
    let blank = |row: usize, col: usize| matches!(values[row * cols + col], Variant::Empty);
    let mut row_start = 0;
    let mut row_end = rows;
    if row_mode & 1 != 0 {
        while row_start < row_end && (0..cols).all(|col| blank(row_start, col)) {
            row_start += 1;
        }
    }
    if row_mode & 2 != 0 {
        while row_end > row_start && (0..cols).all(|col| blank(row_end - 1, col)) {
            row_end -= 1;
        }
    }
    let mut col_start = 0;
    let mut col_end = cols;
    if col_mode & 1 != 0 {
        while col_start < col_end && (row_start..row_end).all(|row| blank(row, col_start)) {
            col_start += 1;
        }
    }
    if col_mode & 2 != 0 {
        while col_end > col_start && (row_start..row_end).all(|row| blank(row, col_end - 1)) {
            col_end -= 1;
        }
    }
    let mut result = Vec::with_capacity((row_end - row_start) * (col_end - col_start));
    for row in row_start..row_end {
        for col in col_start..col_end {
            result.push(values[row * cols + col].clone());
        }
    }
    Ok(wrap_array(result))
}
