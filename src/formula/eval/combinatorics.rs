//! Combinatorics.

use super::*;

// ── COMBIN ───────────────────────────────────────────────────────────────────

pub(super) fn func_combin(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("COMBIN requires 2 arguments".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)? as i64;
    let k = to_float(&evaluate(&args[1], cells)?)? as i64;
    if n < 0 || k < 0 || k > n {
        return Ok(Variant::Error(ExcelError::Num));
    }
    // Multiplicative formula: ∏ (n-i)/(i+1) for i in 0..k  — avoids factorial overflow
    let k = k.min(n - k);
    let mut result = 1f64;
    for i in 0..k {
        result = result * (n - i) as f64 / (i + 1) as f64;
        if !result.is_finite() {
            break;
        }
    }
    Ok(as_integer_if_whole(result.round()))
}

pub(super) fn func_combina(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("COMBINA requires 2 arguments".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    let k = to_float(&evaluate(&args[1], cells)?)?;
    if !n.is_finite()
        || !k.is_finite()
        || n < 0.0
        || k < 0.0
        || n.fract() != 0.0
        || k.fract() != 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let n = n as u64;
    let k = k as u64;
    if n == 0 {
        return Ok(Variant::Integer(if k == 0 { 1 } else { 0 }));
    }
    let total = n.saturating_add(k).saturating_sub(1);
    if total > i64::MAX as u64 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let choose_k = k.min(total.saturating_sub(k));
    let mut result = 1.0;
    for i in 0..choose_k {
        result = result * (total - i) as f64 / (i + 1) as f64;
        if !result.is_finite() {
            break;
        }
    }
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result.round()))
}

// ── Math & Combinatorics ──────────────────────────────────────────────────────

pub(super) fn func_fact(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("FACT requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)? as i64;
    if n < 0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if n > 170 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = 1f64;
    for i in 2..=n {
        result *= i as f64;
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn func_factdouble(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("FACTDOUBLE requires 1 argument".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    // Excel accepts the empty product at -1 and at zero. The lower
    // bound is checked before truncating the fractional part.
    if !value.is_finite() || !(-1.0..=300.0).contains(&value) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = 1.0;
    let mut n = value as i64;
    while n > 1 {
        result *= n as f64;
        n -= 2;
    }
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn func_permut(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("PERMUT requires 2 arguments".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)? as i64;
    let k = to_float(&evaluate(&args[1], cells)?)? as i64;
    if n < 0 || k < 0 || k > n {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = 1f64;
    for i in (n - k + 1)..=n {
        result *= i as f64;
        if !result.is_finite() {
            break;
        }
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn func_permutationa(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("PERMUTATIONA requires 2 arguments".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    let k = to_float(&evaluate(&args[1], cells)?)?;
    if !n.is_finite()
        || !k.is_finite()
        || n < 0.0
        || k < 0.0
        || n.fract() != 0.0
        || k.fract() != 0.0
        || n > 1.0e6
        || k > 1024.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = n.powf(k);
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn gcd_two(mut a: u64, mut b: u64) -> u64 {
    while b != 0 {
        let t = b;
        b = a % b;
        a = t;
    }
    a
}

pub(super) fn func_gcd(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("GCD requires at least 1 argument".into());
    }
    let vals = collect_all(args, cells)?;
    let mut result = 0u64;
    for v in &vals {
        let n = to_float(v)? as i64;
        if n < 0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        result = gcd_two(result, n as u64);
    }
    Ok(Variant::Integer(result as i64))
}

pub(super) fn func_lcm(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("LCM requires at least 1 argument".into());
    }
    let vals = collect_all(args, cells)?;
    let mut result = 1u64;
    for v in &vals {
        let n = to_float(v)? as i64;
        if n < 0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        let n = n as u64;
        let g = gcd_two(result, n);
        if g == 0 {
            result = 0;
            break;
        }
        result = match (result / g).checked_mul(n) {
            Some(r) => r,
            None => return Ok(Variant::Error(ExcelError::Num)),
        };
    }
    if result > i64::MAX as u64 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Integer(result as i64))
}

pub(super) fn func_quotient(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("QUOTIENT requires 2 arguments".into());
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let den = to_float(&evaluate(&args[1], cells)?)?;
    if den == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Integer((num / den).trunc() as i64))
}

pub(super) fn func_sign(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("SIGN requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    Ok(Variant::Integer(if n > 0.0 {
        1
    } else if n < 0.0 {
        -1
    } else {
        0
    }))
}

pub(super) fn func_multinomial(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("MULTINOMIAL requires at least 1 argument".into());
    }
    let values = collect_all(args, cells)?;
    let mut total = 0u64;
    let mut denominator = 1.0;
    for value in values {
        let number = to_float(&value)?;
        if !number.is_finite() || number < 0.0 || number.fract() != 0.0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        let number = number as u64;
        total = match total.checked_add(number) {
            Some(total) if total <= 170 => total,
            _ => return Ok(Variant::Error(ExcelError::Num)),
        };
        for factor in 2..=number {
            denominator *= factor as f64;
        }
    }
    let mut numerator = 1.0;
    for factor in 2..=total {
        numerator *= factor as f64;
    }
    let result = numerator / denominator;
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result.round()))
}

pub(super) fn paired_sum<F>(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
    operation: F,
) -> Result<Variant, String>
where
    F: Fn(f64, f64) -> f64,
{
    let (left, right) = match collect_paired(args, cells, name) {
        Err(error) if error.ends_with(statistics::NO_PAIRS) => {
            return Ok(Variant::Error(ExcelError::DivZero));
        }
        pairs => pairs?,
    };
    let result = left
        .iter()
        .zip(right.iter())
        .map(|(a, b)| operation(*a, *b))
        .sum::<f64>();
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn func_sumx2my2(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    paired_sum(args, cells, "SUMX2MY2", |a, b| a * a - b * b)
}

pub(super) fn func_sumx2py2(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    paired_sum(args, cells, "SUMX2PY2", |a, b| a * a + b * b)
}

pub(super) fn func_sumxmy2(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    match paired_sum(args, cells, "SUMXMY2", |a, b| (a - b) * (a - b)) {
        Err(error) if error.contains("equal length") => Ok(Variant::Error(ExcelError::NA)),
        result => result,
    }
}

pub(super) fn func_seriessum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("SERIESSUM requires 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let n = to_float(&evaluate(&args[1], cells)?)?;
    let m = to_float(&evaluate(&args[2], cells)?)?;
    let coefficients = collect_values(&args[3], cells)?
        .into_iter()
        .filter_map(|value| as_f64(&value))
        .collect::<Vec<_>>();
    if !x.is_finite()
        || !n.is_finite()
        || !m.is_finite()
        || coefficients.is_empty()
        || coefficients.iter().any(|value| !value.is_finite())
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = 0.0;
    for (index, coefficient) in coefficients.into_iter().enumerate() {
        result += coefficient * x.powf(n + m * index as f64);
    }
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}
