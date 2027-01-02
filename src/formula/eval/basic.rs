//! Arithmetic, logical, text and rounding functions.

use super::*;

pub(super) fn func_sum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    // Fast path: single Range — iterate cell refs without cloning into Vec<Variant>
    if args.len() == 1
        && let FormulaExpr::Range { c1, r1, c2, r2, .. } = &args[0]
    {
        let mut sum = 0f64;
        for row in *r1..=*r2 {
            for col in *c1..=*c2 {
                if let Some(value) = cell_ref(cells, row, col) {
                    if let Variant::Error(error) = value {
                        return Ok(Variant::Error(error.clone()));
                    }
                    if let Some(f) = as_f64(value) {
                        sum += f;
                    }
                }
            }
        }
        return Ok(as_integer_if_whole(sum));
    }
    let sum: f64 = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values.into_iter().sum(),
        Err(error) => return Ok(Variant::Error(error)),
    };
    Ok(as_integer_if_whole(sum))
}

pub(super) fn func_average(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    // Excel includes numeric text and logical values supplied as direct
    // arguments to AVERAGE, while values of those types inside a reference
    // remain excluded. `collect_direct_numeric_args` applies that distinction
    // per argument rather than flattening everything through one coercion rule.
    let nums = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(nums.iter().sum::<f64>() / nums.len() as f64))
}

/// Collect values for SUM/AVERAGE using Excel's reference-vs-direct-argument
/// coercion rule: numbers in a range are numeric, while scalar text and
/// logical arguments are coerced as direct arguments. Array-producing
/// expressions contribute their numeric elements without treating text as a
/// scalar argument.
pub(super) fn collect_direct_numeric_args(
    args: &[FormulaExpr],
    cells: &CellMap,
    coerce_direct: bool,
) -> Result<Vec<f64>, ExcelError> {
    let mut values = Vec::new();
    for arg in args {
        // A single cell is a reference too: its text and logical values are
        // left out like those of a range.
        let is_reference = matches!(arg, FormulaExpr::Range { .. } | FormulaExpr::CellRef { .. })
            || matches!(arg, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("OFFSET"));
        if is_reference {
            let mut first_error = None;
            for_each_collected(arg, cells, |value| {
                if let Variant::Error(error) = value {
                    first_error.get_or_insert_with(|| error.clone());
                } else if first_error.is_none() {
                    values.extend(as_f64(value));
                }
            })
            .map_err(|_| ExcelError::Value)?;
            if let Some(error) = first_error {
                return Err(error);
            }
            continue;
        }
        match evaluate(arg, cells).map_err(|_| ExcelError::Value)? {
            Variant::Array(array) => {
                for value in array {
                    if let Variant::Error(error) = value {
                        return Err(error);
                    }
                    if let Some(number) = as_f64(&value) {
                        values.push(number);
                    }
                }
            }
            Variant::VbaArray(array) => {
                for value in array.elements {
                    if let Variant::Error(error) = value {
                        return Err(error);
                    }
                    if let Some(number) = as_f64(&value) {
                        values.push(number);
                    }
                }
            }
            Variant::Error(error) => return Err(error),
            value if coerce_direct => {
                values.push(to_float(&value).map_err(|_| ExcelError::Value)?);
            }
            Variant::Integer(value) => values.push(value as f64),
            Variant::Float(value) => values.push(value),
            Variant::Currency(value) => values.push(elixcee_types::currency_to_f64(value)),
            _ => {}
        }
    }
    Ok(values)
}

pub(super) fn func_percentof(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("PERCENTOF requires 2 arguments".into());
    }
    let subset = to_float(&func_sum(&args[0..1], cells)?)?;
    let all = to_float(&func_sum(&args[1..2], cells)?)?;
    if !subset.is_finite() || !all.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if all == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(as_integer_if_whole(subset / all))
}

pub(super) fn append_a_value(value: Variant, values: &mut Vec<f64>) -> Result<(), ExcelError> {
    match value {
        Variant::Empty => {}
        Variant::Integer(n) => values.push(n as f64),
        Variant::Float(value) => values.push(value),
        Variant::Currency(value) => values.push(elixcee_types::currency_to_f64(value)),
        Variant::Boolean(value) => values.push(if value { 1.0 } else { 0.0 }),
        Variant::Str(text) => values.push(text.parse::<f64>().unwrap_or(0.0)),
        Variant::Error(error) => return Err(error),
        Variant::Array(values_array) => {
            for value in values_array {
                append_a_value(value, values)?;
            }
        }
        Variant::VbaArray(array) => {
            for value in array.elements {
                append_a_value(value, values)?;
            }
        }
        Variant::Null | Variant::Record(_) => {}
        Variant::Date(value) => values.push(value as f64),
    }
    Ok(())
}

pub(super) fn collect_a_values(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Vec<f64>, ExcelError> {
    let mut values = Vec::new();
    for arg in args {
        let is_reference = matches!(arg, FormulaExpr::Range { .. } | FormulaExpr::CellRef { .. })
            || matches!(arg, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("OFFSET"));
        for value in collect_values(arg, cells).map_err(|_| ExcelError::Value)? {
            match value {
                // Text in a reference counts as 0, even text that reads as a number.
                Variant::Str(_) if is_reference => values.push(0.0),
                value => append_a_value(value, &mut values)?,
            }
        }
    }
    Ok(values)
}

pub(super) fn func_averagea(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let values = match collect_a_values(args, cells) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if values.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(
        values.iter().sum::<f64>() / values.len() as f64,
    ))
}

pub(super) fn func_min(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("MIN requires at least 1 argument".into());
    }
    // Excel coerces numeric text and logical values supplied directly to MIN;
    // the same values inside a referenced range remain excluded.
    let values = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    Ok(as_integer_if_whole(
        values.into_iter().reduce(f64::min).unwrap_or(0.0),
    ))
}

pub(super) fn func_max(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("MAX requires at least 1 argument".into());
    }
    // Keep direct-argument coercion aligned with Excel while preserving
    // reference semantics for text and logical cells.
    let values = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    Ok(as_integer_if_whole(
        values.into_iter().reduce(f64::max).unwrap_or(0.0),
    ))
}

pub(super) fn func_mina(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let values = match collect_a_values(args, cells) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    Ok(as_integer_if_whole(
        values.into_iter().reduce(f64::min).unwrap_or(0.0),
    ))
}

pub(super) fn func_maxa(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let values = match collect_a_values(args, cells) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    Ok(as_integer_if_whole(
        values.into_iter().reduce(f64::max).unwrap_or(0.0),
    ))
}

pub(super) fn func_count(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let mut count = 0usize;
    for arg in args {
        let is_reference = matches!(arg, FormulaExpr::Range { .. })
            || matches!(arg, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("OFFSET"));
        if matches!(arg, FormulaExpr::Range { .. }) {
            for_each_collected(arg, cells, |value| {
                count += usize::from(matches!(
                    value,
                    Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
                ));
            })?;
            continue;
        }
        for value in if is_reference {
            collect_values(arg, cells)?
        } else {
            vec![evaluate(arg, cells)?]
        } {
            count += match value {
                Variant::Integer(_) | Variant::Float(_) | Variant::Date(_) => 1,
                // Excel counts logical values and numeric text supplied as
                // direct scalar arguments, but not those values in a range.
                Variant::Boolean(_) if !is_reference => 1,
                Variant::Str(text) if !is_reference && text.parse::<f64>().is_ok() => 1,
                Variant::Array(values) => values
                    .into_iter()
                    .filter(|value| {
                        matches!(
                            value,
                            Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
                        )
                    })
                    .count(),
                Variant::VbaArray(array) => array
                    .elements
                    .into_iter()
                    .filter(|value| {
                        matches!(
                            value,
                            Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
                        )
                    })
                    .count(),
                _ => 0,
            };
        }
    }
    Ok(Variant::Integer(count as i64))
}

pub(super) fn func_counta(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let mut count = 0usize;
    if args
        .iter()
        .all(|arg| matches!(arg, FormulaExpr::Range { .. }))
    {
        let mut seen = 0usize;
        for arg in args {
            for_each_collected(arg, cells, |value| {
                seen += 1;
                count += usize::from(!matches!(value, Variant::Empty));
            })?;
            if array_too_large(seen, 1) {
                return Err(array_limit_error("function arguments"));
            }
        }
        return Ok(Variant::Integer(count as i64));
    }
    for value in collect_all(args, cells)? {
        count += match value {
            Variant::Array(values) => values
                .into_iter()
                .filter(|value| !matches!(value, Variant::Empty))
                .count(),
            Variant::VbaArray(array) => array
                .elements
                .into_iter()
                .filter(|value| !matches!(value, Variant::Empty))
                .count(),
            value if !matches!(value, Variant::Empty) => 1,
            _ => 0,
        };
    }
    Ok(Variant::Integer(count as i64))
}

pub(super) fn func_parity(
    args: &[FormulaExpr],
    cells: &CellMap,
    even: bool,
) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err(format!(
            "{} requires 1 argument",
            if even { "ISEVEN" } else { "ISODD" }
        ));
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    if !value.is_finite() || value < i64::MIN as f64 || value > i64::MAX as f64 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let integer = value.trunc() as i64;
    Ok(Variant::Boolean((integer % 2 == 0) == even))
}

// ── Logical ───────────────────────────────────────────────────────────────────

pub(super) fn func_if(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("IF requires 2 or 3 arguments".into());
    }
    let condition = evaluate(&args[0], cells)?;
    if let Variant::Error(error) = condition {
        return Ok(Variant::Error(error));
    }
    let condition_values = match condition {
        Variant::Array(ref values) => Some(values.clone()),
        Variant::VbaArray(ref array) => Some(ThinVec::from(array.elements.as_slice())),
        _ => None,
    };
    if let Some(condition_values) = condition_values {
        let true_value = evaluate_operand(&args[1], cells)?;
        let false_value = if args.len() == 3 {
            evaluate_operand(&args[2], cells)?
        } else {
            Variant::Boolean(false)
        };
        let values = |value: Variant| match value {
            Variant::Array(values) => values,
            Variant::VbaArray(array) => array.elements.into(),
            scalar => vec![scalar].into(),
        };
        let true_values = values(true_value);
        let false_values = values(false_value);
        let broadcast = |branch: &[Variant], index: usize| -> Result<Variant, ExcelError> {
            if branch.len() == 1 {
                Ok(branch[0].clone())
            } else if branch.len() == condition_values.len() {
                Ok(branch[index].clone())
            } else {
                Err(ExcelError::Value)
            }
        };
        let mut result = Vec::with_capacity(condition_values.len());
        for (index, condition) in condition_values.iter().enumerate() {
            if let Variant::Error(error) = condition {
                result.push(Variant::Error(error.clone()));
                continue;
            }
            let branch = if is_truthy(condition) {
                &true_values
            } else {
                &false_values
            };
            match broadcast(branch, index) {
                Ok(value) => result.push(value),
                Err(error) => return Ok(Variant::Error(error)),
            }
        }
        return Ok(Variant::Array(result.into()));
    }
    let truth = match &condition {
        Variant::Str(_) => match condition_text(&condition) {
            Some(truth) => truth,
            None => return Ok(Variant::Error(ExcelError::Value)),
        },
        other => is_truthy(other),
    };
    if truth {
        evaluate(&args[1], cells)
    } else if args.len() == 3 {
        evaluate(&args[2], cells)
    } else {
        Ok(Variant::Boolean(false))
    }
}

pub(super) fn func_and(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    logical_fold(args, cells, true, |result, value| result && value)
}

pub(super) fn func_or(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    logical_fold(args, cells, false, |result, value| result || value)
}

/// AND/OR: text and blanks inside a reference are ignored, and an argument
/// list with no logical value at all is `#VALUE!`.
fn logical_fold(
    args: &[FormulaExpr],
    cells: &CellMap,
    start: bool,
    fold: fn(bool, bool) -> bool,
) -> Result<Variant, String> {
    let mut first_error = None;
    let mut result = start;
    let mut seen = false;
    for a in args {
        let is_reference = matches!(a, FormulaExpr::Range { .. } | FormulaExpr::CellRef { .. })
            || matches!(a, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("OFFSET"));
        let values = if is_reference {
            collect_values(a, cells)?
        } else {
            // Text typed into the argument list may spell a logical value.
            variant_values(match evaluate(a, cells)? {
                Variant::Str(s) if s.eq_ignore_ascii_case("true") => Variant::Boolean(true),
                Variant::Str(s) if s.eq_ignore_ascii_case("false") => Variant::Boolean(false),
                // Text that reads as a number is refused; other text is
                // ignored below.
                Variant::Str(s) if s.trim().parse::<f64>().is_ok() => {
                    Variant::Error(ExcelError::Value)
                }
                value => value,
            })
        };
        for value in values {
            match value {
                Variant::Error(error) => {
                    first_error.get_or_insert(error);
                }
                Variant::Str(_) => {}
                Variant::Empty if is_reference => {}
                value => {
                    seen = true;
                    result = fold(result, is_truthy(&value));
                }
            }
        }
    }
    if let Some(error) = first_error {
        return Ok(Variant::Error(error));
    }
    if !seen {
        return Ok(Variant::Error(ExcelError::Value));
    }
    Ok(Variant::Boolean(result))
}

/// A scalar condition of IF/NOT: text must read TRUE or FALSE.
fn condition_text(value: &Variant) -> Option<bool> {
    match value {
        Variant::Str(s) if s.eq_ignore_ascii_case("true") => Some(true),
        Variant::Str(s) if s.eq_ignore_ascii_case("false") => Some(false),
        _ => None,
    }
}

pub(super) fn func_not(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("NOT requires 1 argument".into());
    }
    let value = evaluate(&args[0], cells)?;
    match value {
        Variant::Error(error) => Ok(Variant::Error(error)),
        Variant::Array(values) => Ok(Variant::Array(
            values
                .into_iter()
                .map(|value| match value {
                    Variant::Error(error) => Variant::Error(error),
                    value => Variant::Boolean(!is_truthy(&value)),
                })
                .collect(),
        )),
        Variant::VbaArray(array) => Ok(Variant::Array(
            array
                .elements
                .into_iter()
                .map(|value| match value {
                    Variant::Error(error) => Variant::Error(error),
                    value => Variant::Boolean(!is_truthy(&value)),
                })
                .collect(),
        )),
        value @ Variant::Str(_) => Ok(match condition_text(&value) {
            Some(truth) => Variant::Boolean(!truth),
            None => Variant::Error(ExcelError::Value),
        }),
        value => Ok(Variant::Boolean(!is_truthy(&value))),
    }
}

pub(super) fn func_boolean_constant(args: &[FormulaExpr], value: bool) -> Result<Variant, String> {
    if !args.is_empty() {
        return Err(format!(
            "{} takes no arguments",
            if value { "TRUE" } else { "FALSE" }
        ));
    }
    Ok(Variant::Boolean(value))
}

pub(super) fn func_iferror(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("IFERROR requires 2 arguments".into());
    }
    match evaluate(&args[0], cells) {
        Ok(Variant::Array(values)) => {
            let fallback = variant_values(evaluate(&args[1], cells)?);
            map_error_fallback(values.into(), fallback, |_| true)
        }
        Ok(Variant::VbaArray(array)) => {
            let fallback = variant_values(evaluate(&args[1], cells)?);
            map_error_fallback(array.elements, fallback, |_| true)
        }
        Ok(Variant::Error(_)) | Err(_) => evaluate(&args[1], cells),
        Ok(v) => Ok(v),
    }
}

/// Return the fallback only for Excel's `#N/A` error.
///
/// Unlike IFERROR, IFNA must preserve other worksheet errors such as
/// `#DIV/0!` and `#VALUE!`. The fallback remains lazy so lookup formulas do
/// not evaluate an unused branch.
pub(super) fn func_ifna(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("IFNA requires 2 arguments".into());
    }
    match evaluate(&args[0], cells) {
        Ok(Variant::Array(values)) => {
            let fallback = variant_values(evaluate(&args[1], cells)?);
            map_error_fallback(values.into(), fallback, |error| error == &ExcelError::NA)
        }
        Ok(Variant::VbaArray(array)) => {
            let fallback = variant_values(evaluate(&args[1], cells)?);
            map_error_fallback(array.elements, fallback, |error| error == &ExcelError::NA)
        }
        Ok(Variant::Error(ExcelError::NA)) => evaluate(&args[1], cells),
        Ok(value) => Ok(value),
        Err(error) => Err(error),
    }
}

pub(super) fn variant_values(value: Variant) -> Vec<Variant> {
    match value {
        Variant::Array(values) => values.into(),
        Variant::VbaArray(array) => array.elements,
        scalar => vec![scalar],
    }
}

pub(super) fn map_error_fallback(
    values: Vec<Variant>,
    fallback: Vec<Variant>,
    replace: impl Fn(&ExcelError) -> bool,
) -> Result<Variant, String> {
    if fallback.len() != 1 && fallback.len() != values.len() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let mut result = Vec::with_capacity(values.len());
    for (index, value) in values.into_iter().enumerate() {
        let replacement = if fallback.len() == 1 {
            fallback[0].clone()
        } else {
            fallback[index].clone()
        };
        match value {
            Variant::Error(error) if replace(&error) => result.push(replacement),
            value => result.push(value),
        }
    }
    Ok(Variant::Array(result.into()))
}

// ── Text ──────────────────────────────────────────────────────────────────────

pub(super) fn func_left(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("LEFT requires 1 or 2 arguments".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let n = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        1.0
    };
    if n < 0.0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let n = n as usize;
    Ok(Variant::Str(s.chars().take(n).collect()))
}

pub(super) fn func_right(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("RIGHT requires 1 or 2 arguments".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let n = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        1.0
    };
    if n < 0.0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let n = n as usize;
    let chars: Vec<char> = s.chars().collect();
    Ok(Variant::Str(
        chars[chars.len().saturating_sub(n)..].iter().collect(),
    ))
}

pub(super) fn func_mid(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("MID requires 3 arguments".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let start = to_float(&evaluate(&args[1], cells)?)?;
    let len = to_float(&evaluate(&args[2], cells)?)?;
    if start < 1.0 || len < 0.0 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    Ok(Variant::Str(
        s.chars()
            .skip(start as usize - 1)
            .take(len as usize)
            .collect(),
    ))
}

pub(super) fn func_len(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("LEN requires 1 argument".into());
    }
    Ok(for_each_value(
        operator_operand(&args[0], cells)?.0,
        |value| Variant::Integer(crate::formula::cjk::utf16_len(&to_str(value)) as i64),
    ))
}

// DBCS byte width: ASCII = 1, everything else = 2 (matches Excel's LENB/LEFTB/etc.)
pub(super) fn char_byte_width(c: char) -> usize {
    crate::formula::cjk::dbcs_width(c)
}

pub(super) fn str_byte_len(s: &str) -> usize {
    s.chars().map(char_byte_width).sum()
}

pub(super) fn func_lenb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("LENB requires 1 argument".into());
    }
    Ok(Variant::Integer(
        str_byte_len(&to_str(&evaluate(&args[0], cells)?)) as i64,
    ))
}

pub(super) fn func_leftb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("LEFTB requires 1 or 2 arguments".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let n = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)? as usize
    } else {
        1
    };
    let mut result = String::new();
    let mut bytes = 0;
    for c in s.chars() {
        let w = char_byte_width(c);
        if bytes + w > n {
            break;
        }
        bytes += w;
        result.push(c);
    }
    Ok(Variant::Str(result.into()))
}

pub(super) fn func_rightb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("RIGHTB requires 1 or 2 arguments".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let n = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)? as usize
    } else {
        1
    };
    let chars: Vec<char> = s.chars().collect();
    let mut result = Vec::new();
    let mut bytes = 0;
    for &c in chars.iter().rev() {
        let w = char_byte_width(c);
        if bytes + w > n {
            break;
        }
        bytes += w;
        result.push(c);
    }
    result.reverse();
    Ok(Variant::Str(result.into_iter().collect()))
}

pub(super) fn func_midb(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("MIDB requires 3 arguments".into());
    }
    let s = to_str(&evaluate(&args[0], cells)?);
    let start_b = (to_float(&evaluate(&args[1], cells)?)? as usize).saturating_sub(1);
    let num_bytes = to_float(&evaluate(&args[2], cells)?)? as usize;
    let mut result = String::new();
    let mut pos = 0usize;
    for c in s.chars() {
        let w = char_byte_width(c);
        if pos >= start_b {
            let taken = result.chars().map(char_byte_width).sum::<usize>();
            if taken + w > num_bytes {
                break;
            }
            result.push(c);
        }
        pos += w;
    }
    Ok(Variant::Str(result.into()))
}

// ── Rounding ──────────────────────────────────────────────────────────────────

/// ROUND, ROUNDUP and ROUNDDOWN work on the 15 digits Excel shows, so
/// `ROUND(1.005,2)` is 1.01 although the stored double is below 1.005.
fn round_to(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
    round: fn(f64) -> f64,
) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err(format!("{name} requires 2 arguments"));
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let digits = to_float(&evaluate(&args[1], cells)?)? as i32;
    let mult = 10_f64.powi(digits);
    let scaled = sig15(sig15(num) * mult);
    if !scaled.is_finite() {
        return Ok(as_integer_if_whole(num));
    }
    Ok(as_integer_if_whole(round(scaled) / mult))
}

pub(super) fn func_round(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    round_to(args, cells, "ROUND", f64::round)
}

pub(super) fn func_roundup(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    round_to(args, cells, "ROUNDUP", |x| x.abs().ceil().copysign(x))
}

pub(super) fn func_rounddown(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    round_to(args, cells, "ROUNDDOWN", f64::trunc)
}

pub(super) fn func_concatenate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let mut s = String::new();
    for a in args {
        s.push_str(&to_str(&evaluate(a, cells)?));
        if text_too_long(s.len()) {
            return Ok(Variant::Error(ExcelError::Value));
        }
    }
    Ok(Variant::Str(s.into()))
}

/// CONCAT joins every item of its ranges and arrays, with nothing between.
pub(super) fn func_concat(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let mut s = String::new();
    for value in super::operators::collect_all(args, cells)? {
        if matches!(value, Variant::Error(_)) {
            return Ok(value);
        }
        s.push_str(&to_str(&value));
        if text_too_long(s.len()) {
            return Ok(Variant::Error(ExcelError::Value));
        }
    }
    Ok(Variant::Str(s.into()))
}

pub(super) fn func_text(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("TEXT requires 2 arguments".into());
    }
    let value = evaluate(&args[0], cells)?;
    let fmt = match evaluate(&args[1], cells)? {
        Variant::Error(error) => return Ok(Variant::Error(error)),
        other => to_str(&other),
    };
    let format =
        crate::formula::numfmt::NumberFormat::parse(&fmt, crate::formula::current_locale());
    let number = |n: f64| {
        if fmt == "@" {
            return Some(crate::formula::numfmt::general(n));
        }
        let text = format.as_ref()?.number(n)?;
        // A negative number that rounds to zero shows no sign.
        let zero = !text.bytes().any(|b| matches!(b, b'1'..=b'9'));
        Some(match text.strip_prefix('-') {
            Some(rest) if n < 0.0 && zero && !fmt.contains(';') => rest.to_string(),
            _ => text,
        })
    };
    let text = match value {
        Variant::Error(error) => return Ok(Variant::Error(error)),
        _ if format.is_none() => return Ok(Variant::Error(ExcelError::Value)),
        Variant::Integer(n) => number(n as f64),
        Variant::Float(f) => number(f),
        Variant::Currency(value) => number(elixcee_types::currency_to_f64(value)),
        Variant::Date(d) => number(d as f64),
        Variant::Empty | Variant::Null => number(0.0),
        Variant::Boolean(b) => Some(if b { "TRUE" } else { "FALSE" }.to_string()),
        // Numeric text is formatted as the number it spells, like Excel.
        Variant::Str(s) => match s.trim().parse::<f64>() {
            Ok(n) => number(n),
            Err(_) => format.as_ref().map(|format| format.text(&s)),
        },
        Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) => {
            return Ok(Variant::Error(ExcelError::Value));
        }
    };
    Ok(text.map_or(Variant::Error(ExcelError::Value), |text| {
        Variant::Str(text.into())
    }))
}
