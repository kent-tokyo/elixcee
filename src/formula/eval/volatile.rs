//! RAND, caller context and WORKDAY.

use super::*;

// ── RANDARRAY ─────────────────────────────────────────────────────────────────
//
// Thread-local xorshift64 PRNG — no external crate needed.

use std::cell::Cell;
thread_local! {
    static RAND_STATE: Cell<u64> = const { Cell::new(0) };
}

pub(super) fn next_rand_f64() -> f64 {
    RAND_STATE.with(|state| {
        let mut s = state.get();
        if s == 0 {
            // Seed once from the system clock (nanosecond resolution).
            s = std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .map(|d| {
                    let ns = d.subsec_nanos() as u64;
                    let secs = d.as_secs().wrapping_mul(6_364_136_223_846_793_005);
                    ns ^ secs ^ 0x9e37_79b9_7f4a_7c15
                })
                .unwrap_or(0xdead_beef_cafe_1234);
            if s == 0 {
                s = 1;
            }
        }
        // xorshift64
        s ^= s << 13;
        s ^= s >> 7;
        s ^= s << 17;
        state.set(s);
        // Map to [0, 1)
        (s >> 11) as f64 / (1u64 << 53) as f64
    })
}

thread_local! {
    static RAND_LAST: Cell<f64> = const { Cell::new(0.0) };
}

pub(super) fn seed_rand(seed: u64) {
    // splitmix64 spreads small seeds (`Randomize 1`, `Rnd(-1)`) across the state.
    let mut z = seed.wrapping_add(0x9e37_79b9_7f4a_7c15);
    z = (z ^ (z >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    z ^= z >> 31;
    RAND_STATE.with(|state| state.set(if z == 0 { 1 } else { z }));
}

/// VBA `Rnd([number])`: below zero reseeds from the number, so the same
/// negative argument always gives the same value; zero repeats the most
/// recent value; above zero or omitted gives the next value. Values are in
/// [0, 1). The sequence is not the one Excel's VBA produces.
pub(crate) fn vba_rnd(number: Option<f64>) -> f64 {
    match number {
        Some(0.0) => RAND_LAST.with(Cell::get),
        Some(n) if n < 0.0 => {
            seed_rand(n.to_bits());
            let v = next_rand_f64();
            RAND_LAST.with(|last| last.set(v));
            v
        }
        _ => {
            let v = next_rand_f64();
            RAND_LAST.with(|last| last.set(v));
            v
        }
    }
}

/// VBA `Randomize [seed]`: reseeds the generator, from the seed when given
/// and from the clock otherwise.
pub(crate) fn vba_randomize(seed: Option<f64>) {
    match seed {
        Some(n) => seed_rand(n.to_bits() ^ 0x5a5a_5a5a_5a5a_5a5a),
        None => RAND_STATE.with(|state| state.set(0)),
    }
}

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
