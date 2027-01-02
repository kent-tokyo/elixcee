//! Trigonometry, LET, LAMBDA and reference functions.

use super::*;

// ── Trigonometry ──────────────────────────────────────────────────────────────

pub(super) fn func_pi(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if !args.is_empty() {
        return Err("PI takes no arguments".into());
    }
    Ok(Variant::Float(std::f64::consts::PI))
}

pub(super) fn func_trig1(
    args: &[FormulaExpr],
    cells: &CellMap,
    f: fn(f64) -> f64,
) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("Trig function requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    let result = f(n);
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

/// SIN, COS and TAN: Excel refuses arguments of 2^27 and beyond.
pub(super) fn func_periodic(
    args: &[FormulaExpr],
    cells: &CellMap,
    f: fn(f64) -> f64,
) -> Result<Variant, String> {
    if args.len() == 1 && to_float(&evaluate(&args[0], cells)?)?.abs() >= 134_217_728.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    func_trig1(args, cells, f)
}

pub(super) fn func_atan2(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("ATAN2 requires 2 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?; // Excel: x-coordinate first
    let y = to_float(&evaluate(&args[1], cells)?)?; // then y-coordinate
    if x == 0.0 && y == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(y.atan2(x)))
}

pub(super) fn func_extended_trig(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err(format!("{name} requires 1 argument"));
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    if !value.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = match name {
        "SINH" => value.sinh(),
        "COSH" => value.cosh(),
        "TANH" => value.tanh(),
        "ASINH" => {
            let magnitude = value.abs();
            // Excel uses the logarithmic form on the magnitude, including
            // the rounding before the logarithm for very small inputs.
            (magnitude + (magnitude * magnitude + 1.0).sqrt())
                .ln()
                .copysign(value)
        }
        "ACOSH" if value >= 1.0 => value.acosh(),
        "ACOSH" => return Ok(Variant::Error(ExcelError::Num)),
        "ATANH" if value.abs() < 1.0 => value.atanh(),
        "ATANH" => return Ok(Variant::Error(ExcelError::Num)),
        "SEC" if value.cos() != 0.0 => 1.0 / value.cos(),
        "SEC" => return Ok(Variant::Error(ExcelError::DivZero)),
        "SECH" => 1.0 / value.cosh(),
        "CSC" if value.sin() != 0.0 => 1.0 / value.sin(),
        "CSC" => return Ok(Variant::Error(ExcelError::DivZero)),
        "CSCH" if value != 0.0 => 1.0 / value.sinh(),
        "CSCH" => return Ok(Variant::Error(ExcelError::DivZero)),
        "COT" if value.tan() != 0.0 => 1.0 / value.tan(),
        "COT" => return Ok(Variant::Error(ExcelError::DivZero)),
        "COTH" if value != 0.0 => 1.0 / value.tanh(),
        "COTH" => return Ok(Variant::Error(ExcelError::DivZero)),
        "ACOT" => (std::f64::consts::FRAC_PI_2 - value.atan()).rem_euclid(std::f64::consts::PI),
        "ACOTH" if value.abs() > 1.0 => 0.5 * ((value + 1.0) / (value - 1.0)).ln(),
        "ACOTH" => return Ok(Variant::Error(ExcelError::Num)),
        _ => unreachable!(),
    };
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

// ── Info ──────────────────────────────────────────────────────────────────────

pub(super) fn func_countblank(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let blank =
        |v: &Variant| matches!(v, Variant::Empty) || matches!(v, Variant::Str(s) if s.is_empty());
    let ranges: Option<Vec<_>> = args.iter().map(plain_range).collect();
    let n = match ranges {
        Some(ranges) if !ranges.is_empty() => {
            let mut n = 0;
            for (first, last) in ranges {
                for_each_in_rows(cells, first, last, |v| n += usize::from(blank(v)));
            }
            n
        }
        _ => collect_all(args, cells)?
            .iter()
            .filter(|v| blank(v))
            .count(),
    };
    Ok(Variant::Integer(n as i64))
}

pub(super) fn func_address(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 5 {
        return Err("ADDRESS requires 2 to 5 arguments".into());
    }
    let row = to_float(&evaluate(&args[0], cells)?)?;
    let col = to_float(&evaluate(&args[1], cells)?)?;
    let abs_num = if args.len() >= 3 {
        to_float(&evaluate(&args[2], cells)?)? as i32
    } else {
        1
    };
    let a1 = args.len() < 4 || is_truthy(&evaluate(&args[3], cells)?);
    if !(1.0..1_048_577.0).contains(&row) || !(1.0..16_385.0).contains(&col) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let (row, col) = (row as u32, col as u32);
    let (row_absolute, col_absolute) = match abs_num {
        1 => (true, true),
        2 => (true, false),
        3 => (false, true),
        _ => (false, false),
    };
    let addr = if a1 {
        let mark = |absolute| if absolute { "$" } else { "" };
        format!(
            "{}{}{}{row}",
            mark(col_absolute),
            num_to_col_letter(col),
            mark(row_absolute)
        )
    } else {
        let part = |letter, n, absolute| {
            if absolute {
                format!("{letter}{n}")
            } else {
                format!("{letter}[{n}]")
            }
        };
        part('R', row, row_absolute) + &part('C', col, col_absolute)
    };
    let addr = match args.get(4) {
        Some(sheet) => {
            let sheet = to_str(&evaluate(sheet, cells)?);
            // `[Book]Sheet` needs quotes only if the sheet name does.
            let name = sheet
                .strip_prefix('[')
                .and_then(|rest| rest.split_once(']'))
                .map_or(sheet.as_str(), |(_, name)| name);
            let plain = name.chars().all(|c| c.is_alphanumeric() || c == '_')
                && !name.starts_with(|c: char| c.is_ascii_digit());
            if plain {
                format!("{sheet}!{addr}")
            } else {
                format!("'{}'!{addr}", sheet.replace('\'', "''"))
            }
        }
        None => addr,
    };
    Ok(Variant::Str(addr.into()))
}

pub(super) fn num_to_col_letter(mut col: u32) -> String {
    let mut s = String::new();
    while col > 0 {
        let rem = ((col - 1) % 26) as u8;
        s.push((b'A' + rem) as char);
        col = (col - 1) / 26;
    }
    s.chars().rev().collect()
}

// ── LET ───────────────────────────────────────────────────────────────────────

pub(super) fn func_let(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    // =LET(x, val1, y, val2, ..., result_expr)
    // Must have odd number of args: 2*n+1
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return Err("LET requires an odd number of arguments: LET(name, val, ..., result)".into());
    }
    let mut args = args.to_vec();
    let mut frame = Frame::default();
    let mut i = 0;
    let mut held = ArrayBytes::default();
    while i < args.len() - 1 {
        let name = match &args[i] {
            FormulaExpr::FuncCall { name, args } if args.is_empty() => name.clone(),
            _ => return Err("LET: name arguments must be identifiers".into()),
        };
        if is_reference_expr(&args[i + 1]) {
            // A name bound to a reference stands for the reference itself, so
            // SUM(x), ROWS(x) and x*2 see the range and its shape.
            let reference = args[i + 1].clone();
            for later in &mut args[i + 2..] {
                *later = substitute_name(later, &name, &reference);
            }
            frame.insert(name, BindingValue::Omitted);
        } else {
            push_bindings(frame.clone());
            let val = evaluate(&args[i + 1], cells); // evaluated with current scope
            pop_bindings();
            frame.insert(name, BindingValue::Value(held.keep(val?)?));
        }
        i += 2;
    }
    push_bindings(frame);
    let result = evaluate(&args[args.len() - 1], cells);
    pop_bindings();
    result
}

/// The LET body with every bound name replaced by its expression, for
/// working out the shape the LET spills into.
pub(crate) fn let_reference_body(args: &[FormulaExpr]) -> Option<FormulaExpr> {
    let (body, bindings) = args.split_last()?;
    let mut body = body.clone();
    for pair in bindings.chunks(2).rev() {
        let [FormulaExpr::FuncCall { name, args }, value] = pair else {
            return None;
        };
        if !args.is_empty() {
            return None;
        }
        body = substitute_name(&body, name, value);
    }
    Some(body)
}

pub(super) fn is_reference_expr(expr: &FormulaExpr) -> bool {
    matches!(
        expr,
        FormulaExpr::Range { .. } | FormulaExpr::CellRef { .. }
    )
}

/// `expr` with every free use of the identifier `name` replaced by
/// `with`. An inner LET or LAMBDA that rebinds `name` is left alone.
pub(super) fn substitute_name(expr: &FormulaExpr, name: &str, with: &FormulaExpr) -> FormulaExpr {
    match expr {
        FormulaExpr::FuncCall { name: callee, args }
            if args.is_empty() && callee.eq_ignore_ascii_case(name) =>
        {
            with.clone()
        }
        FormulaExpr::FuncCall { name: callee, args } => {
            let binds_name = (callee.eq_ignore_ascii_case("LET")
                || callee.eq_ignore_ascii_case("LAMBDA"))
                && args.iter().any(|arg| {
                    matches!(arg, FormulaExpr::FuncCall { name: bound, args }
                        if args.is_empty() && bound.eq_ignore_ascii_case(name))
                });
            if binds_name {
                return expr.clone();
            }
            FormulaExpr::FuncCall {
                name: callee.clone(),
                args: args
                    .iter()
                    .map(|a| substitute_name(a, name, with))
                    .collect(),
            }
        }
        FormulaExpr::BinOp { op, lhs, rhs } => FormulaExpr::BinOp {
            op: op.clone(),
            lhs: Box::new(substitute_name(lhs, name, with)),
            rhs: Box::new(substitute_name(rhs, name, with)),
        },
        FormulaExpr::UnaryMinus(inner) => {
            FormulaExpr::UnaryMinus(Box::new(substitute_name(inner, name, with)))
        }
        FormulaExpr::Call { callee, args } => FormulaExpr::Call {
            callee: Box::new(substitute_name(callee, name, with)),
            args: args
                .iter()
                .map(|a| substitute_name(a, name, with))
                .collect(),
        },
        other => other.clone(),
    }
}

// ── LAMBDA (structural — arg is inspected as AST, not evaluated to a value) ──

/// Extract `(params, body)` from a `LAMBDA(p1, p2, ..., body)` expression node.
pub(super) fn extract_lambda(expr: &FormulaExpr) -> Result<(Vec<String>, &FormulaExpr), String> {
    match expr {
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("LAMBDA") => {
            if args.len() < 2 {
                return Err("LAMBDA requires at least 2 arguments".into());
            }
            let params: Result<Vec<String>, String> = args[..args.len() - 1]
                .iter()
                .map(|a| match a {
                    FormulaExpr::FuncCall { name, args } if args.is_empty() => Ok(name.clone()),
                    _ => Err("LAMBDA: parameter names must be identifiers".into()),
                })
                .collect();
            Ok((params?, &args[args.len() - 1]))
        }
        _ => Err("expected a LAMBDA expression".into()),
    }
}

/// LAMBDA(...) in expression context just returns a sentinel — use extract_lambda at call sites.
pub(super) fn func_lambda(_args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    Ok(Variant::Str("#LAMBDA".into())) // placeholder (not useful as a value by itself)
}

/// Call a LAMBDA with the given argument values.
pub(super) fn call_lambda(
    lambda_expr: &FormulaExpr,
    arg_vals: Vec<Variant>,
    cells: &CellMap,
) -> Result<Variant, String> {
    call_lambda_bindings(
        lambda_expr,
        arg_vals.into_iter().map(BindingValue::Value).collect(),
        cells,
    )
}

pub(super) fn evaluate_lambda_call(
    lambda_expr: &FormulaExpr,
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.iter().any(is_reference_expr) {
        // reference arguments stand for the reference itself, as in LET
        let (params, body) = extract_lambda(lambda_expr)?;
        let mut body = body.clone();
        for (param, arg) in params.iter().zip(args) {
            if is_reference_expr(arg) {
                body = substitute_name(&body, param, arg);
            }
        }
        let mut lambda_args: Vec<FormulaExpr> = params
            .iter()
            .map(|param| FormulaExpr::FuncCall {
                name: param.clone(),
                args: vec![],
            })
            .collect();
        lambda_args.push(body);
        let substituted = FormulaExpr::FuncCall {
            name: "LAMBDA".into(),
            args: lambda_args,
        };
        let remaining = args
            .iter()
            .map(|arg| {
                if is_reference_expr(arg) {
                    FormulaExpr::Bool(false)
                } else {
                    arg.clone()
                }
            })
            .collect::<Vec<_>>();
        return evaluate_lambda_call_values(&substituted, &remaining, cells);
    }
    evaluate_lambda_call_values(lambda_expr, args, cells)
}

pub(super) fn evaluate_lambda_call_values(
    lambda_expr: &FormulaExpr,
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    let arg_bindings = args
        .iter()
        .map(|arg| match arg {
            FormulaExpr::Omitted => Ok(BindingValue::Omitted),
            _ => evaluate(arg, cells).map(BindingValue::Value),
        })
        .collect::<Result<Vec<_>, _>>()?;
    call_lambda_bindings(lambda_expr, arg_bindings, cells)
}

pub(super) fn call_lambda_bindings(
    lambda_expr: &FormulaExpr,
    arg_bindings: Vec<BindingValue>,
    cells: &CellMap,
) -> Result<Variant, String> {
    check_formula_deadline()?;
    let (params, body) = extract_lambda(lambda_expr)?;
    if arg_bindings.len() > params.len() {
        return Err(format!(
            "LAMBDA: expected at most {} args, got {}",
            params.len(),
            arg_bindings.len()
        ));
    }
    let mut frame = Frame::default();
    let mut arg_bindings = arg_bindings.into_iter();
    for name in params {
        frame.insert(name, arg_bindings.next().unwrap_or(BindingValue::Omitted));
    }
    push_bindings(frame);
    let result = evaluate(body, cells);
    pop_bindings();
    result
}

pub(super) fn func_makearray(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("MAKEARRAY requires 3 arguments".into());
    }
    let rows = to_float(&evaluate(&args[0], cells)?)?;
    let cols = to_float(&evaluate(&args[1], cells)?)?;
    if !rows.is_finite()
        || !cols.is_finite()
        || rows < 1.0
        || cols < 1.0
        || rows.fract() != 0.0
        || cols.fract() != 0.0
    {
        return Err("MAKEARRAY dimensions must be positive integers".into());
    }
    let rows = rows as usize;
    let cols = cols as usize;
    let element_count = rows
        .checked_mul(cols)
        .ok_or_else(|| "MAKEARRAY dimensions are too large".to_string())?;
    if element_count > MAX_ARRAY_ELEMENTS {
        return Err("MAKEARRAY dimensions exceed the element limit".into());
    }
    let lambda = &args[2];
    let mut result = Vec::with_capacity(element_count);
    let mut held = ArrayBytes::default();
    for row in 1..=rows {
        for col in 1..=cols {
            result.push(held.keep(call_lambda(
                lambda,
                vec![Variant::Integer(row as i64), Variant::Integer(col as i64)],
                cells,
            )?)?);
        }
    }
    Ok(wrap_array(result))
}

// ── MAP ───────────────────────────────────────────────────────────────────────

pub(super) fn func_map(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("MAP requires at least 2 arguments".into());
    }
    let lambda_expr = &args[args.len() - 1];
    // Single-array case: MAP(array, LAMBDA(x, body))
    // Multi-array case: MAP(a1, a2, ..., LAMBDA(x,y,...,body))
    let arrays: Vec<Vec<Variant>> = (0..args.len() - 1)
        .map(|i| collect_values(&args[i], cells))
        .collect::<Result<_, _>>()?;
    let len = arrays.first().map(|a| a.len()).unwrap_or(0);
    if arrays.iter().any(|a| a.len() != len) {
        return Err("MAP: all array arguments must have equal length".into());
    }
    let mut held = ArrayBytes::default();
    let result: Result<Vec<Variant>, String> = (0..len)
        .map(|i| {
            let vals: Vec<Variant> = arrays.iter().map(|a| a[i].clone()).collect();
            held.keep(call_lambda(lambda_expr, vals, cells)?)
        })
        .collect();
    Ok(wrap_array(result?))
}

// ── REDUCE ────────────────────────────────────────────────────────────────────

pub(super) fn func_reduce(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 {
        return Err(
            "REDUCE requires 3 arguments: REDUCE(initial, array, LAMBDA(acc,x,body))".into(),
        );
    }
    let mut acc = evaluate(&args[0], cells)?;
    let data = collect_values(&args[1], cells)?;
    let lambda = &args[2];
    for val in data {
        acc = call_lambda(lambda, vec![acc, val], cells)?;
    }
    Ok(acc)
}

// ── SCAN ──────────────────────────────────────────────────────────────────────

pub(super) fn func_scan(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 {
        return Err("SCAN requires 3 arguments: SCAN(initial, array, LAMBDA(acc,x,body))".into());
    }
    let mut acc = evaluate(&args[0], cells)?;
    let data = collect_values(&args[1], cells)?;
    let lambda = &args[2];
    let mut result = vec![];
    let mut held = ArrayBytes::default();
    for val in data {
        acc = call_lambda(lambda, vec![acc.clone(), val], cells)?;
        held.add(&acc)?;
        result.push(acc.clone());
    }
    Ok(wrap_array(result))
}

// ── BYROW / BYCOL ─────────────────────────────────────────────────────────────

pub(super) fn func_byrow(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("BYROW requires 2 arguments".into());
    }
    let lambda = &args[1];
    match &args[0] {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            let mut held = ArrayBytes::default();
            let result: Result<Vec<Variant>, String> = (*r1..=*r2)
                .map(|row| {
                    let row_vals: Vec<Variant> =
                        (*c1..=*c2).map(|col| cell_val(cells, row, col)).collect();
                    held.keep(call_lambda(lambda, vec![line_arg(row_vals)], cells)?)
                })
                .collect();
            Ok(wrap_array(result?))
        }
        other => by_line_of_array(other, lambda, cells, true),
    }
}

pub(super) fn func_bycol(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("BYCOL requires 2 arguments".into());
    }
    let lambda = &args[1];
    match &args[0] {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            let mut held = ArrayBytes::default();
            let result: Result<Vec<Variant>, String> = (*c1..=*c2)
                .map(|col| {
                    let col_vals: Vec<Variant> =
                        (*r1..=*r2).map(|row| cell_val(cells, row, col)).collect();
                    held.keep(call_lambda(lambda, vec![line_arg(col_vals)], cells)?)
                })
                .collect();
            Ok(wrap_array(result?))
        }
        other => by_line_of_array(other, lambda, cells, false),
    }
}

/// BYROW/BYCOL over a computed array (`{1,2;3,4}`, `SEQUENCE(3,2)`, ...):
/// call the lambda once per row (or column) of the array's 2-D shape.
pub(super) fn by_line_of_array(
    expr: &FormulaExpr,
    lambda: &FormulaExpr,
    cells: &CellMap,
    by_row: bool,
) -> Result<Variant, String> {
    let value = evaluate(expr, cells)?;
    let Variant::Array(items) = value else {
        return call_lambda(lambda, vec![value], cells);
    };
    let (rows, cols) = array_shape_for_expr(expr, cells, items.len());
    if rows * cols != items.len() || rows == 0 || cols == 0 {
        return call_lambda(lambda, vec![Variant::Array(items)], cells);
    }
    let lines = if by_row { rows } else { cols };
    let mut held = ArrayBytes::default();
    let results: Result<Vec<Variant>, String> = (0..lines)
        .map(|line| {
            let values = if by_row {
                items[line * cols..(line + 1) * cols].to_vec()
            } else {
                (0..rows).map(|r| items[r * cols + line].clone()).collect()
            };
            held.keep(call_lambda(lambda, vec![line_arg(values)], cells)?)
        })
        .collect();
    Ok(wrap_array(results?))
}

/// One row/column handed to a BYROW/BYCOL lambda as its single argument.
pub(super) fn line_arg(mut values: Vec<Variant>) -> Variant {
    if values.len() == 1 {
        values.pop().unwrap_or(Variant::Empty)
    } else {
        Variant::Array(values.into())
    }
}

// ── INDIRECT ──────────────────────────────────────────────────────────────────

/// What an INDIRECT call refers to: its corners, and the row offset of the
/// sheet during a workbook recalculation. `None` for text that is not a
/// reference.
pub(super) fn indirect_target(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Option<(Corners, u32)>, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("INDIRECT requires 1 or 2 arguments".into());
    }
    let addr_str = match evaluate(&args[0], cells)? {
        Variant::Str(s) => s,
        other => return Err(format!("INDIRECT: expected string, got {}", other)),
    };
    let a1 = args
        .get(1)
        .map(|arg| evaluate(arg, cells).map(|value| is_truthy(&value)))
        .transpose()?
        .unwrap_or(true);
    let (sheet, addr) = split_sheet_qualifier(addr_str.trim());
    let reference = if a1 {
        without_anchors(addr.trim()).and_then(|plain| crate::types::parse_range_addr(&plain))
    } else {
        parse_r1c1_range(addr.trim())
    };
    // "8:8" and "H:H": whole rows or columns, stopping at the last used cell.
    let whole = if reference.is_none() && a1 {
        without_anchors_lines(addr.trim())
    } else {
        None
    };
    let Some(((r1, c1), (r2, c2))) = reference.or(whole) else {
        return Ok(None);
    };
    // Inside a workbook recalculation every sheet sits at a row offset; an
    // unqualified reference means the formula's own sheet.
    let offset = SHEET_OFFSETS.with(|context| {
        let context = context.borrow();
        match (&*context, &sheet) {
            (Some(ctx), Some(name)) => ctx.offsets.get(&name.to_ascii_lowercase()).copied(),
            (Some(ctx), None) => Some(ctx.host_offset),
            (None, Some(_)) => None,
            (None, None) => Some(0),
        }
    });
    let Some(offset) = offset else {
        return Ok(None);
    };
    Ok(Some((((r1, c1), (r2, c2)), offset)))
}

pub(super) type Corners = ((u32, u32), (u32, u32));

/// A `"3:5"` or `"B:C"` address as corners, with the open side bounded by
/// `WHOLE_LINE_LIMIT` cells.
fn without_anchors_lines(addr: &str) -> Option<Corners> {
    const ROW_LIMIT: u32 = 65_536;
    const COL_LIMIT: u32 = 256;
    let (first, second) = addr.split_once(':')?;
    let first = first.trim().trim_start_matches('$');
    let second = second.trim().trim_start_matches('$');
    let number = |text: &str| {
        (!text.is_empty() && text.bytes().all(|b| b.is_ascii_digit()))
            .then(|| text.parse::<u32>().ok())
            .flatten()
            .filter(|&row| row > 0 && row <= 1_048_576)
    };
    if let (Some(r1), Some(r2)) = (number(first), number(second)) {
        return Some(((r1, 1), (r2, COL_LIMIT)));
    }
    let column = |text: &str| {
        (!text.is_empty() && text.len() <= 3 && text.bytes().all(|b| b.is_ascii_alphabetic()))
            .then(|| {
                text.bytes().fold(0, |n, b| {
                    n * 26 + u32::from(b.to_ascii_uppercase() - b'A') + 1
                })
            })
            .filter(|&col| col <= 16_384)
    };
    let (c1, c2) = (column(first)?, column(second)?);
    Some(((1, c1), (ROW_LIMIT, c2)))
}

pub(super) fn func_indirect(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some((((r1, c1), (r2, c2)), offset)) = indirect_target(args, cells)? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let (top, bottom) = (r1.min(r2), r1.max(r2));
    let (left, right) = (c1.min(c2), c1.max(c2));
    // A range this large is a whole row or column: stop at the last used cell.
    let (bottom, right) = if u64::from(bottom - top + 1) * u64::from(right - left + 1) > 4096 {
        let used = cells
            .keys()
            .filter(|&&(row, col)| {
                (top + offset..=bottom + offset).contains(&row) && (left..=right).contains(&col)
            })
            .fold((top + offset, left), |(r, c), &(row, col)| {
                (r.max(row), c.max(col))
            });
        (used.0 - offset, used.1)
    } else {
        (bottom, right)
    };
    let mut values = Vec::new();
    for row in top..=bottom {
        for col in left..=right {
            values.push(cell_val(cells, row + offset, col));
        }
    }
    Ok(wrap_array(values))
}

/// Drops the `$` of an A1 address (`$A$1:B$2`). `None` if one stands
/// anywhere else than before a column or a row.
fn without_anchors(addr: &str) -> Option<std::borrow::Cow<'_, str>> {
    if !addr.contains('$') {
        return Some(addr.into());
    }
    let mut plain = String::with_capacity(addr.len());
    for (i, piece) in addr.split(':').enumerate() {
        if i > 0 {
            plain.push(':');
        }
        let piece = piece.trim();
        let piece = piece.strip_prefix('$').unwrap_or(piece);
        let digits = piece.find(|c: char| !c.is_ascii_alphabetic() && c != '$')?;
        let (column, row) = piece.split_at(digits);
        let column = column.strip_suffix('$').unwrap_or(column);
        if column.contains('$') || row.contains('$') {
            return None;
        }
        plain.push_str(column);
        plain.push_str(row);
    }
    Some(plain.into())
}

/// Splits `Sheet!A1` / `'My Sheet'!A1` into the sheet name and the address.
pub(super) fn split_sheet_qualifier(text: &str) -> (Option<String>, &str) {
    if let Some(rest) = text.strip_prefix('\'') {
        let bytes = rest.as_bytes();
        let mut i = 0;
        let mut name = String::new();
        while i < bytes.len() {
            if bytes[i] == b'\'' {
                if bytes.get(i + 1) == Some(&b'\'') {
                    name.push('\'');
                    i += 2;
                    continue;
                }
                return match rest[i + 1..].strip_prefix('!') {
                    Some(addr) => (Some(name), addr),
                    None => (None, text),
                };
            }
            let ch = rest[i..].chars().next().unwrap_or_default();
            name.push(ch);
            i += ch.len_utf8();
        }
        return (None, text);
    }
    match text.rsplit_once('!') {
        Some((sheet, addr)) if !sheet.is_empty() => (Some(sheet.to_string()), addr),
        _ => (None, text),
    }
}

/// Parse the absolute R1C1 form accepted by INDIRECT(...,FALSE).
/// Relative R\[delta\]C\[delta\] references need a caller cell context and are
/// deliberately rejected by this context-free formula evaluator.
pub(super) fn parse_r1c1_range(addr: &str) -> Option<((u32, u32), (u32, u32))> {
    fn parse_piece(piece: &str) -> Option<(u32, u32)> {
        let piece = piece.trim().to_ascii_uppercase();
        let (row_text, col_text) = piece.strip_prefix('R')?.split_once('C')?;
        if row_text.is_empty()
            || col_text.is_empty()
            || row_text.starts_with('[')
            || col_text.starts_with('[')
        {
            return None;
        }
        let row = row_text.parse::<u32>().ok()?;
        let col = col_text.parse::<u32>().ok()?;
        if row == 0 || col == 0 {
            return None;
        }
        Some((row, col))
    }
    if let Some((left, right)) = addr.split_once(':') {
        Some((parse_piece(left)?, parse_piece(right)?))
    } else {
        let cell = parse_piece(addr)?;
        Some((cell, cell))
    }
}

// ── OFFSET ────────────────────────────────────────────────────────────────────

pub(super) fn func_offset(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let values = match offset_values(args, cells) {
        Ok(values) => values,
        Err(error) if error.contains("outside the worksheet") => {
            return Ok(Variant::Error(ExcelError::Ref));
        }
        Err(error) => return Err(error),
    };
    Ok(wrap_array(values))
}
