//! RAND, caller context and WORKDAY.

use super::*;

// ── RANDARRAY ─────────────────────────────────────────────────────────────────
//
// Thread-local xorshift64 PRNG — no external crate needed.

pub(super) use elixcee_vba::formula::rand::next_rand_f64;
#[allow(unused_imports)]
pub(crate) use elixcee_vba::formula::rand::{seed_rand, vba_randomize, vba_rnd};

pub(super) fn func_randarray(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let dimension = |arg: &FormulaExpr| -> Result<usize, String> {
        if matches!(arg, FormulaExpr::Omitted) {
            return Ok(1);
        }
        match evaluate(arg, cells)? {
            Variant::Integer(value) if value > 0 => {
                usize::try_from(value).map_err(|_| "RANDARRAY dimension is too large".to_string())
            }
            Variant::Float(value) if value.is_finite() && value.fract() == 0.0 && value > 0.0 => {
                if value > usize::MAX as f64 {
                    Err("RANDARRAY dimension is too large".into())
                } else {
                    Ok(value as usize)
                }
            }
            _ => Err("RANDARRAY dimensions must be positive integers".into()),
        }
    };
    let rows = if !args.is_empty() {
        dimension(&args[0])?
    } else {
        1
    };
    let cols = if args.len() >= 2 {
        dimension(&args[1])?
    } else {
        1
    };
    let min = if args.len() >= 3 {
        to_float(&evaluate(&args[2], cells)?)?
    } else {
        0.0
    };
    let max = match args.get(3) {
        Some(arg) if !matches!(arg, FormulaExpr::Omitted) => to_float(&evaluate(arg, cells)?)?,
        _ => 1.0,
    };
    let whole = if args.len() >= 5 {
        is_truthy(&evaluate(&args[4], cells)?)
    } else {
        false
    };
    if max < min {
        return Err("RANDARRAY: max must be >= min".into());
    }
    let n = rows
        .checked_mul(cols)
        .ok_or_else(|| "RANDARRAY dimensions are too large".to_string())?;
    if n > MAX_ARRAY_ELEMENTS {
        return Err("RANDARRAY dimensions exceed the element limit".into());
    }
    let result: Vec<Variant> = (0..n)
        .map(|_| {
            let v = min + next_rand_f64() * (max - min);
            if whole {
                as_integer_if_whole(v.floor())
            } else {
                Variant::Float(v)
            }
        })
        .collect();
    Ok(wrap_array(result))
}

// ── WORKDAY ──────────────────────────────────────────────────────────────────

pub(super) fn func_workday(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("WORKDAY requires 2 or 3 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let days = to_float(&evaluate(&args[1], cells)?)? as i64;
    let mask = [false, false, false, false, false, true, true]; // Sat+Sun
    let holidays: std::collections::HashSet<i64> = if args.len() == 3 {
        collect_values(&args[2], cells)?
            .iter()
            .filter_map(|v| to_float(v).ok().map(|f| f as i64))
            .collect()
    } else {
        std::collections::HashSet::new()
    };
    if days.saturating_abs() > MAX_DAY_SPAN || start.saturating_abs() > MAX_DAY_SPAN {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut current = start;
    let mut remaining = days.abs();
    let step = if days >= 0 { 1i64 } else { -1 };
    while remaining > 0 {
        current += step;
        if !is_weekend_intl(current, &mask) && !holidays.contains(&current) {
            remaining -= 1;
        }
    }
    Ok(Variant::Date(current))
}
