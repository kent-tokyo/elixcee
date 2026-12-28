//! Rounding and math.

use super::*;

// ── Rounding ──────────────────────────────────────────────────────────────────

pub(super) fn func_floor(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("FLOOR requires at least 1 argument".into());
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let sig = if args.len() >= 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        1.0
    };
    if sig == 0.0 {
        return Ok(match num == 0.0 {
            true => Variant::Integer(0),
            false => Variant::Error(ExcelError::DivZero),
        });
    }
    // A positive number with a negative significance is #NUM! in Excel.
    if num > 0.0 && sig < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(sig15(num / sig).floor() * sig))
}

/// `FLOOR.MATH(number, [significance], [mode])` and `CEILING.MATH`. The sign of
/// the significance is ignored; for a negative number a nonzero mode rounds
/// toward zero (FLOOR.MATH) or away from zero (CEILING.MATH).
pub(super) fn func_round_math(
    args: &[FormulaExpr],
    cells: &CellMap,
    ceiling: bool,
) -> Result<Variant, String> {
    let name = if ceiling {
        "CEILING.MATH"
    } else {
        "FLOOR.MATH"
    };
    if args.is_empty() || args.len() > 3 {
        return Err(format!("{name} requires 1 to 3 arguments"));
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let sig = match args.get(1) {
        Some(arg) if !matches!(arg, FormulaExpr::Omitted) => {
            to_float(&evaluate(arg, cells)?)?.abs()
        }
        _ => 1.0,
    };
    let mode = match args.get(2) {
        Some(arg) if !matches!(arg, FormulaExpr::Omitted) => to_float(&evaluate(arg, cells)?)?,
        _ => 0.0,
    };
    if sig == 0.0 {
        return Ok(Variant::Integer(0));
    }
    let q = sig15(num / sig);
    let up = if num < 0.0 && mode != 0.0 {
        !ceiling
    } else {
        ceiling
    };
    Ok(as_integer_if_whole(
        if up { q.ceil() } else { q.floor() } * sig,
    ))
}

pub(super) fn func_ceiling(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("CEILING requires at least 1 argument".into());
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let sig = if args.len() >= 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        1.0
    };
    if sig == 0.0 {
        return Ok(Variant::Integer(0));
    }
    if num > 0.0 && sig < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(sig15(num / sig).ceil() * sig))
}

pub(super) fn func_mround(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("MROUND requires 2 arguments".into());
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let mult = to_float(&evaluate(&args[1], cells)?)?;
    if mult == 0.0 {
        return Ok(Variant::Integer(0));
    }
    if (num < 0.0) != (mult < 0.0) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    // Compare only the fractional part with half. A narrow absolute
    // tolerance covers the observed decimal midpoints without growing with
    // the quotient: 1.15 / 0.1 rounds up, while 6.05 / 0.1 rounds down.
    let quotient = (num / mult).abs();
    let whole = quotient.floor();
    let fraction = quotient - whole;
    let round_up = fraction >= 0.5 - 16.0 * f64::EPSILON;
    let count = whole + f64::from(round_up);
    Ok(as_integer_if_whole(sig15(count * mult)))
}

pub(super) fn func_precise_round(
    args: &[FormulaExpr],
    cells: &CellMap,
    ceiling: bool,
) -> Result<Variant, String> {
    let name = if ceiling {
        "CEILING.PRECISE"
    } else {
        "FLOOR.PRECISE"
    };
    if args.is_empty() || args.len() > 2 {
        return Err(format!("{name} requires 1 or 2 arguments"));
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let significance = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)?.abs()
    } else {
        1.0
    };
    if !num.is_finite() || !significance.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if significance == 0.0 || num == 0.0 {
        return Ok(Variant::Integer(0));
    }
    let quotient = sig15(num / significance);
    let magnitude = if ceiling {
        quotient.ceil() * significance
    } else {
        quotient.floor() * significance
    };
    Ok(as_integer_if_whole(magnitude))
}

pub(super) fn func_even_odd(
    args: &[FormulaExpr],
    cells: &CellMap,
    even: bool,
) -> Result<Variant, String> {
    let name = if even { "EVEN" } else { "ODD" };
    if args.len() != 1 {
        return Err(format!("{name} requires 1 argument"));
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    if !num.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut magnitude = sig15(num.abs()).ceil();
    if even {
        if (magnitude as i64) % 2 != 0 {
            magnitude += 1.0;
        }
    } else if (magnitude as i64) % 2 == 0 {
        magnitude += 1.0;
    }
    Ok(as_integer_if_whole(num.signum() * magnitude))
}

// ── Math ──────────────────────────────────────────────────────────────────────

pub(super) fn func_abs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ABS requires 1 argument".into());
    }
    let value = evaluate(&args[0], cells)?;
    if let Variant::Array(_) = value {
        return Ok(for_each_value(value, |item| {
            to_float(item)
                .map(|n| as_integer_if_whole(n.abs()))
                .unwrap_or(Variant::Error(ExcelError::Value))
        }));
    }
    Ok(as_integer_if_whole(to_float(&value)?.abs()))
}

pub(super) fn func_sqrt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("SQRT requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    if n < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(n.sqrt()))
}

pub(super) fn func_sqrtpi(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("SQRTPI requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    if !n.is_finite() || n < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole((n * std::f64::consts::PI).sqrt()))
}

pub(super) fn func_power(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("POWER requires 2 arguments".into());
    }
    broadcast_binary(&args[0], &args[1], cells, &scalar_power)
}

pub(super) fn func_exp(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("EXP requires 1 argument".into());
    }
    let result = to_float(&evaluate(&args[0], cells)?)?.exp();
    Ok(match result.is_finite() {
        true => Variant::Float(result),
        false => Variant::Error(ExcelError::Num),
    })
}

pub(super) fn func_log(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("LOG requires at least 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    if n <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let base = if args.len() >= 2 {
        to_float(&evaluate(&args[1], cells)?)?
    } else {
        10.0
    };
    if base == 1.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    if base <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(n.log(base)))
}

pub(super) fn func_log10(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("LOG10 requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    if n <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(n.log10()))
}

pub(super) fn func_ln(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("LN requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    if n <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(n.ln()))
}
