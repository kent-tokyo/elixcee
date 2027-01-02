//! SUBTOTAL and further numeric functions.

use super::*;
use crate::vm::CellContent;

// ── SUBTOTAL ──────────────────────────────────────────────────────────────────

pub(super) fn is_nested_aggregate_formula(formula: &str) -> bool {
    let normalized: String = formula
        .chars()
        .filter(|character| !character.is_whitespace())
        .flat_map(char::to_uppercase)
        .collect();
    // Formulas loaded from a file are stored without the `=`.
    let normalized = normalized.strip_prefix('=').unwrap_or(&normalized);
    let normalized = normalized.strip_prefix("_XLFN.").unwrap_or(normalized);
    normalized.starts_with("SUBTOTAL(") || normalized.starts_with("AGGREGATE(")
}

/// Collect AGGREGATE inputs while preserving worksheet errors and nested
/// aggregate provenance. Ordinary collection helpers intentionally flatten
/// values for most functions; AGGREGATE needs the extra information because
/// its options select whether errors and nested SUBTOTAL/AGGREGATE results are
/// ignored.
pub(super) fn collect_aggregate_values(
    args: &[FormulaExpr],
    cells: &CellMap,
    ignore_nested: bool,
    skip: RowSkip,
) -> Result<Vec<Variant>, String> {
    let skip_row = hidden_row_filter(skip);
    let mut values = Vec::new();
    for expr in args {
        match expr {
            FormulaExpr::Range { c1, r1, c2, r2, .. } => {
                let (rmin, rmax) = (r1.min(r2), r1.max(r2));
                let (cmin, cmax) = (c1.min(c2), c1.max(c2));
                let rows = (rmax - rmin + 1) as u64;
                let cols = (cmax - cmin + 1) as u64;
                if rows * cols > 1_000_000 {
                    return Err(format!(
                        "Range too large ({} cells); maximum is 1,000,000",
                        rows * cols
                    ));
                }
                for row in *rmin..=*rmax {
                    if skip_row.as_ref().is_some_and(|skipped| skipped(row)) {
                        continue;
                    }
                    let nested = |cell: &CellContent| {
                        ignore_nested
                            && cell
                                .formula
                                .as_deref()
                                .is_some_and(is_nested_aggregate_formula)
                    };
                    // One column is one lookup; a wider row is read at once.
                    if cmin == cmax {
                        match cells.get(&(row, *cmin)) {
                            Some(cell) if nested(cell) => {}
                            Some(cell) => values.push(cell.value.clone()),
                            None => values.push(Variant::Empty),
                        }
                        continue;
                    }
                    let (keys, contents) = cells.row_span(row, *cmin, *cmax);
                    let mut next = *cmin;
                    for (&(_, col), cell) in keys.iter().zip(contents) {
                        for _ in next..col {
                            values.push(Variant::Empty);
                        }
                        next = col + 1;
                        if !nested(cell) {
                            values.push(cell.value.clone());
                        }
                    }
                    for _ in next..=*cmax {
                        values.push(Variant::Empty);
                    }
                }
            }
            FormulaExpr::FuncCall { name, .. }
                if ignore_nested
                    && (name.eq_ignore_ascii_case("SUBTOTAL")
                        || name.eq_ignore_ascii_case("AGGREGATE")) => {}
            other => values.extend(collect_values(other, cells)?),
        }
    }
    Ok(values)
}

/// The corners of a range argument that `collect_values` accepts.
pub(super) fn plain_range(expr: &FormulaExpr) -> Option<((u32, u32), (u32, u32))> {
    let FormulaExpr::Range { c1, r1, c2, r2, .. } = expr else {
        return None;
    };
    let (rmin, rmax) = (*r1.min(r2), *r1.max(r2));
    let (cmin, cmax) = (*c1.min(c2), *c1.max(c2));
    let size = (u64::from(rmax - rmin) + 1) * (u64::from(cmax - cmin) + 1);
    (size <= 1_000_000).then_some(((rmin, cmin), (rmax, cmax)))
}

pub(super) fn aggregate_option(expr: &FormulaExpr, cells: &CellMap) -> Result<u32, String> {
    let value = to_float(&evaluate(expr, cells)?)?;
    if !value.is_finite() || value.fract() != 0.0 || !(0.0..=7.0).contains(&value) {
        return Err("AGGREGATE: options must be an integer from 0 to 7".into());
    }
    Ok(value as u32)
}

/// Function numbers 1-11 of SUBTOTAL and AGGREGATE over the collected
/// `values` and the numbers among them.
fn reduce_values(
    name: &str,
    function: u32,
    values: &[Variant],
    nums: &[f64],
) -> Result<Variant, String> {
    let no_values = || format!("{name}: no values");
    let at_least = |needed: &str| format!("{name}: at least {needed} required");
    let sum = || nums.iter().sum::<f64>();
    // the sum of squared deviations from the mean
    let squares = || {
        let mean = sum() / nums.len() as f64;
        nums.iter().map(|value| (value - mean).powi(2)).sum::<f64>()
    };
    match function {
        1 if nums.is_empty() => Err(no_values()),
        1 => Ok(Variant::Float(sum() / nums.len() as f64)),
        2 => Ok(Variant::Integer(nums.len() as i64)),
        3 => Ok(Variant::Integer(
            values
                .iter()
                .filter(|value| !matches!(value, Variant::Empty))
                .count() as i64,
        )),
        4 => nums
            .iter()
            .copied()
            .reduce(f64::max)
            .map(as_integer_if_whole)
            .ok_or_else(no_values),
        5 => nums
            .iter()
            .copied()
            .reduce(f64::min)
            .map(as_integer_if_whole)
            .ok_or_else(no_values),
        6 => Ok(as_integer_if_whole(nums.iter().product::<f64>())),
        7 | 10 if nums.len() < 2 => Err(at_least("2 numeric values")),
        7 => Ok(Variant::Float((squares() / (nums.len() - 1) as f64).sqrt())),
        8 | 11 if nums.is_empty() => Err(at_least("1 numeric value")),
        8 => Ok(Variant::Float((squares() / nums.len() as f64).sqrt())),
        9 => Ok(as_integer_if_whole(sum())),
        10 => Ok(Variant::Float(squares() / (nums.len() - 1) as f64)),
        11 => Ok(Variant::Float(squares() / nums.len() as f64)),
        n => Err(format!("{name}: unsupported function_num {n}")),
    }
}

pub(super) fn func_subtotal(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("SUBTOTAL requires at least 2 arguments".into());
    }
    let fn_num = to_float(&evaluate(&args[0], cells)?)? as u32;
    let rest = &args[1..];
    // SUBTOTAL always leaves out rows a filter hides; 101-111 also leave out
    // rows hidden by hand.
    let skip = if fn_num > 100 {
        RowSkip::Hidden
    } else {
        RowSkip::Filtered
    };
    let values = collect_aggregate_values(rest, cells, true, skip)?;
    if let Some(error) = values.iter().find_map(|value| match value {
        Variant::Error(error) => Some(error.clone()),
        _ => None,
    }) {
        return Ok(Variant::Error(error));
    }
    let nums: Vec<f64> = values.iter().filter_map(as_f64).collect();
    reduce_values("SUBTOTAL", fn_num % 100, &values, &nums)
}

// ── Additional Numerical ─────────────────────────────────────────────────────

pub(super) fn func_averageif(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("AVERAGEIF requires 2 or 3 arguments".into());
    }
    let avg_range = args.get(2).unwrap_or(&args[0]);
    if let Some((offsets, Some(area))) =
        range_cache::matching(&[(&args[0], &args[1])], Some(avg_range), cells)?
    {
        let mut nums = Vec::new();
        for &offset in &offsets {
            let value = range_cache::value_at(cells, area, offset).unwrap_or(&Variant::Empty);
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Ok(number) = to_float(value) {
                nums.push(number);
            }
        }
        if nums.is_empty() {
            return Ok(Variant::Error(ExcelError::DivZero));
        }
        return Ok(Variant::Float(nums.iter().sum::<f64>() / nums.len() as f64));
    }
    let range_vals = flatten_values(collect_values(&args[0], cells)?);
    let pcrit = parse_criteria(&evaluate(&args[1], cells)?);
    let avg_vals = if args.len() == 3 {
        flatten_values(collect_values(&args[2], cells)?)
    } else {
        range_vals.clone()
    };
    let mut nums = Vec::new();
    for (rv, av) in range_vals.iter().zip(avg_vals.iter()) {
        if matches_parsed(rv, &pcrit) {
            if let Variant::Error(error) = av {
                return Ok(Variant::Error(error.clone()));
            }
            if let Ok(value) = to_float(av) {
                nums.push(value);
            }
        }
    }
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(nums.iter().sum::<f64>() / nums.len() as f64))
}

pub(super) fn func_averageifs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return Err("AVERAGEIFS requires avg_range then pairs".into());
    }
    let avg_vals = flatten_values(collect_values(&args[0], cells)?);
    let avg_shape = expression_shape(&args[0], cells)?;
    let n = avg_vals.len();
    let mut mask = vec![true; n];
    let mut i = 1;
    while i + 1 < args.len() {
        if ensure_same_shape(avg_shape, &args[i], cells, "AVERAGEIFS").is_err() {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let range_vals = flatten_values(collect_values(&args[i], cells)?);
        let pcrit = parse_criteria(&evaluate(&args[i + 1], cells)?);
        for (j, rv) in range_vals.iter().enumerate() {
            if j < n && !matches_parsed(rv, &pcrit) {
                mask[j] = false;
            }
        }
        i += 2;
    }
    let mut nums = Vec::new();
    for (index, value) in avg_vals.iter().enumerate() {
        if mask[index] {
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Ok(number) = to_float(value) {
                nums.push(number);
            }
        }
    }
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(nums.iter().sum::<f64>() / nums.len() as f64))
}

pub(super) fn func_int(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("INT requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    Ok(as_integer_if_whole(sig15(n).floor()))
}

pub(super) fn func_large(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("LARGE requires 2 arguments".into());
    }
    each_k(&evaluate(&args[1], cells)?, |k| large_of(args, cells, k))
}

/// LARGE and SMALL give one result for each `k` of an array.
fn each_k(k: &Variant, one: impl Fn(f64) -> Result<Variant, String>) -> Result<Variant, String> {
    match k {
        Variant::Array(items) => Ok(Variant::Array(
            items
                .iter()
                .map(|k| one(to_float(k)?))
                .collect::<Result<Vec<_>, _>>()?
                .into(),
        )),
        k => one(to_float(k)?),
    }
}

/// The position `LARGE`/`SMALL` pick: a fraction rounds up, and a `k` below
/// one is no position.
fn order_statistic_index(k: f64) -> usize {
    if k < 1.0 { 0 } else { k.ceil() as usize }
}

fn large_of(args: &[FormulaExpr], cells: &CellMap, k: f64) -> Result<Variant, String> {
    if let Some(sorted) = range_cache::sorted_numbers(cells, &args[0]) {
        let k = order_statistic_index(k);
        if k == 0 || k > sorted.len() {
            return Ok(Variant::Error(ExcelError::Num));
        }
        return Ok(as_integer_if_whole(sorted[sorted.len() - k]));
    }
    let mut nums: Vec<f64> = collect_numbers(&args[0], cells)?;
    let k = order_statistic_index(k);
    if k == 0 || k > nums.len() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    nums.sort_by(|a, b| b.partial_cmp(a).unwrap_or(Ordering::Equal));
    Ok(as_integer_if_whole(nums[k - 1]))
}

pub(super) fn func_small(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("SMALL requires 2 arguments".into());
    }
    each_k(&evaluate(&args[1], cells)?, |k| small_of(args, cells, k))
}

fn small_of(args: &[FormulaExpr], cells: &CellMap, k: f64) -> Result<Variant, String> {
    if let Some(sorted) = range_cache::sorted_numbers(cells, &args[0]) {
        let k = order_statistic_index(k);
        if k == 0 || k > sorted.len() {
            return Ok(Variant::Error(ExcelError::Num));
        }
        return Ok(as_integer_if_whole(sorted[k - 1]));
    }
    let mut nums: Vec<f64> = collect_numbers(&args[0], cells)?;
    let k = order_statistic_index(k);
    if k == 0 || k > nums.len() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    Ok(as_integer_if_whole(nums[k - 1]))
}

pub(super) fn func_maxifs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return Err("MAXIFS requires max_range then pairs".into());
    }
    if let Some((offsets, Some(area))) =
        range_cache::matching(&criteria_pairs(args, 1), Some(&args[0]), cells)?
    {
        let mut best: Option<f64> = None;
        for &offset in &offsets {
            let value = range_cache::value_at(cells, area, offset).unwrap_or(&Variant::Empty);
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Some(number) = as_f64(value) {
                best = Some(best.map_or(number, |current| current.max(number)));
            }
        }
        return Ok(as_integer_if_whole(best.unwrap_or(0.0)));
    }
    let max_vals = flatten_values(collect_values(&args[0], cells)?);
    let max_shape = expression_shape(&args[0], cells)?;
    let n = max_vals.len();
    let mut mask = vec![true; n];
    let mut i = 1;
    while i + 1 < args.len() {
        if ensure_same_shape(max_shape, &args[i], cells, "MAXIFS").is_err() {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let range_vals = flatten_values(collect_values(&args[i], cells)?);
        let pcrit = parse_criteria(&evaluate(&args[i + 1], cells)?);
        for (j, rv) in range_vals.iter().enumerate() {
            if j < n && !matches_parsed(rv, &pcrit) {
                mask[j] = false;
            }
        }
        i += 2;
    }
    let mut max = None;
    for (index, value) in max_vals.iter().enumerate() {
        if mask[index] {
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Some(number) = as_f64(value) {
                max = Some(max.map_or(number, |current: f64| current.max(number)));
            }
        }
    }
    Ok(as_integer_if_whole(max.unwrap_or(0.0)))
}

pub(super) fn func_minifs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return Err("MINIFS requires min_range then pairs".into());
    }
    if let Some((offsets, Some(area))) =
        range_cache::matching(&criteria_pairs(args, 1), Some(&args[0]), cells)?
    {
        let mut best: Option<f64> = None;
        for &offset in &offsets {
            let value = range_cache::value_at(cells, area, offset).unwrap_or(&Variant::Empty);
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Some(number) = as_f64(value) {
                best = Some(best.map_or(number, |current| current.min(number)));
            }
        }
        return Ok(as_integer_if_whole(best.unwrap_or(0.0)));
    }
    let min_vals = flatten_values(collect_values(&args[0], cells)?);
    let min_shape = expression_shape(&args[0], cells)?;
    let n = min_vals.len();
    let mut mask = vec![true; n];
    let mut i = 1;
    while i + 1 < args.len() {
        if ensure_same_shape(min_shape, &args[i], cells, "MINIFS").is_err() {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let range_vals = flatten_values(collect_values(&args[i], cells)?);
        let pcrit = parse_criteria(&evaluate(&args[i + 1], cells)?);
        for (j, rv) in range_vals.iter().enumerate() {
            if j < n && !matches_parsed(rv, &pcrit) {
                mask[j] = false;
            }
        }
        i += 2;
    }
    let mut min = None;
    for (index, value) in min_vals.iter().enumerate() {
        if mask[index] {
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Some(number) = as_f64(value) {
                min = Some(min.map_or(number, |current: f64| current.min(number)));
            }
        }
    }
    Ok(as_integer_if_whole(min.unwrap_or(0.0)))
}

pub(super) fn func_mod(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("MOD requires 2 arguments".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    let d = to_float(&evaluate(&args[1], cells)?)?;
    if d == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    // Excel gives up once the quotient passes about 1.1E+12.
    if (n / d).abs() >= 1.125e12 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut r = n % d;
    if r != 0.0 && (r < 0.0) != (d < 0.0) {
        r += d;
    }
    Ok(as_integer_if_whole(r))
}

pub(super) fn func_percentile(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("PERCENTILE requires 2 arguments".into());
    }
    let mut nums = collect_numbers(&args[0], cells)?;
    let k = to_float(&evaluate(&args[1], cells)?)?;
    if !(0.0..=1.0).contains(&k) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    let pos = k * (nums.len() - 1) as f64;
    let lo = pos.floor() as usize;
    let hi = pos.ceil() as usize;
    let result = if lo == hi {
        nums[lo]
    } else {
        nums[lo] + (pos - lo as f64) * (nums[hi] - nums[lo])
    };
    Ok(as_integer_if_whole(result))
}

pub(super) fn func_percentrank(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("PERCENTRANK requires 2 or 3 arguments".into());
    }
    let nums: Vec<f64> = collect_numbers(&args[0], cells)?;
    let x = to_float(&evaluate(&args[1], cells)?)?;
    let sig = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)? as usize
    } else {
        3
    };
    if nums.is_empty() {
        return Err("PERCENTRANK: no values".into());
    }
    if sig < 1 {
        return Err("PERCENTRANK: significance must be at least 1".into());
    }
    let mut nums = nums;
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    if !x.is_finite() || x < nums[0] || x > nums[nums.len() - 1] {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let rank = if nums.len() == 1 {
        1.0
    } else {
        let below = nums.partition_point(|v| *v < x);
        let position = if nums[below] == x {
            below as f64
        } else {
            // Between two values: interpolate from the last one below x,
            // as Excel does.
            let lo = nums[below - 1];
            let hi = nums[below];
            (below - 1) as f64 + (x - lo) / (hi - lo)
        };
        position / (nums.len() - 1) as f64
    };
    let mult = 10_f64.powi(sig as i32);
    Ok(Variant::Float((rank * mult).floor() / mult))
}

pub(super) fn percentile_value(
    mut nums: Vec<f64>,
    k: f64,
    exclusive: bool,
) -> Result<Variant, String> {
    if nums.is_empty() || !k.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    let n = nums.len() as f64;
    let pos = if exclusive {
        k * (n + 1.0)
    } else {
        k * (n - 1.0) + 1.0
    };
    if pos < 1.0 || pos > n {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let index = pos - 1.0;
    let lo = index.floor() as usize;
    let hi = index.ceil() as usize;
    let value = if lo == hi {
        nums[lo]
    } else {
        nums[lo] + (index - lo as f64) * (nums[hi] - nums[lo])
    };
    Ok(as_integer_if_whole(value))
}

pub(super) fn func_percentile_exc(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("PERCENTILE.EXC requires 2 arguments".into());
    }
    let nums = collect_numbers(&args[0], cells)?;
    let k = to_float(&evaluate(&args[1], cells)?)?;
    percentile_value(nums, k, true)
}

pub(super) fn func_percentrank_exc(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("PERCENTRANK.EXC requires 2 or 3 arguments".into());
    }
    let mut nums: Vec<f64> = collect_numbers(&args[0], cells)?;
    let x = to_float(&evaluate(&args[1], cells)?)?;
    let sig = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)? as i32
    } else {
        3
    };
    if nums.is_empty() || !x.is_finite() || sig < 0 {
        return Err("PERCENTRANK.EXC: invalid argument".into());
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    if x < nums[0] || x > nums[nums.len() - 1] {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let upper = nums.partition_point(|v| *v <= x);
    let rank = if upper == 0 {
        1.0
    } else if upper == nums.len() {
        nums.len() as f64
    } else {
        let hi = nums[upper];
        let lo = nums[upper - 1];
        upper as f64 + if hi == lo { 0.0 } else { (x - lo) / (hi - lo) }
    };
    let value = rank / (nums.len() as f64 + 1.0);
    let mult = 10_f64.powi(sig);
    Ok(Variant::Float((value * mult).floor() / mult))
}

pub(super) fn func_quartile(
    args: &[FormulaExpr],
    cells: &CellMap,
    exclusive: bool,
) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("QUARTILE requires 2 arguments".into());
    }
    let nums = collect_numbers(&args[0], cells)?;
    // a fractional quart is truncated, as in Excel
    let quart = to_float(&evaluate(&args[1], cells)?)?.trunc();
    if !quart.is_finite() || !(0.0..=4.0).contains(&quart) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    percentile_value(nums, quart / 4.0, exclusive)
}

pub(super) fn numeric_args(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<Vec<f64>, String> {
    let values = collect_all(args, cells)?;
    let mut nums = Vec::with_capacity(values.len());
    for value in values {
        if let Variant::Error(error) = value {
            return Err(error.to_string());
        }
        if let Some(number) = as_f64(&value) {
            nums.push(number);
        }
    }
    if nums.iter().any(|v| v.is_nan()) {
        return Err(format!("{name}: error argument"));
    }
    if nums.is_empty() {
        return Err(format!("{name}: no numeric values"));
    }
    Ok(nums)
}

pub(super) fn func_sumsq(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("SUMSQ requires at least 1 argument".into());
    }
    // Logical values and numeric text count only as direct arguments.
    let values = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    Ok(as_integer_if_whole(values.iter().map(|v| v * v).sum()))
}

pub(super) fn func_geomean(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = numeric_args(args, cells, "GEOMEAN")?;
    if nums.iter().any(|v| *v <= 0.0) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        (nums.iter().map(|v| v.ln()).sum::<f64>() / nums.len() as f64).exp(),
    ))
}

pub(super) fn func_harmean(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = numeric_args(args, cells, "HARMEAN")?;
    if nums.iter().any(|v| *v <= 0.0) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(
        nums.len() as f64 / nums.iter().map(|v| 1.0 / v).sum::<f64>(),
    ))
}

pub(super) fn func_devsq(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    // Text and logical values typed as arguments count, as for STDEV.
    let nums = match super::basic::collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    Ok(as_integer_if_whole(
        nums.iter().map(|v| (v - mean).powi(2)).sum(),
    ))
}

pub(super) fn func_avedev(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    // Text and logical values typed as arguments count, as for STDEV.
    let nums = match super::basic::collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(
        nums.iter().map(|v| (v - mean).abs()).sum::<f64>() / nums.len() as f64,
    ))
}

pub(super) fn func_trimmean(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("TRIMMEAN requires 2 arguments".into());
    }
    let mut nums = numeric_args(&args[..1], cells, "TRIMMEAN")?;
    let percent = to_float(&evaluate(&args[1], cells)?)?;
    if !percent.is_finite() || !(0.0..1.0).contains(&percent) {
        return Err("TRIMMEAN: percent must be in [0, 1)".into());
    }
    let trim_each = (nums.len() as f64 * percent / 2.0).floor() as usize;
    if trim_each * 2 >= nums.len() {
        return Err("TRIMMEAN: trimming removes all values".into());
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    let kept = &nums[trim_each..nums.len() - trim_each];
    Ok(Variant::Float(kept.iter().sum::<f64>() / kept.len() as f64))
}

pub(super) fn func_skew(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = numeric_args(args, cells, "SKEW")?;
    if nums.len() < 3 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let sum_sq = nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>();
    if sum_sq == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let s = (sum_sq / (nums.len() - 1) as f64).sqrt();
    let sum_cubed = nums.iter().map(|v| ((v - mean) / s).powi(3)).sum::<f64>();
    Ok(Variant::Float(
        nums.len() as f64 / ((nums.len() - 1) * (nums.len() - 2)) as f64 * sum_cubed,
    ))
}

pub(super) fn func_skew_p(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = numeric_args(args, cells, "SKEW.P")?;
    if nums.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let n = nums.len() as f64;
    let mean = nums.iter().sum::<f64>() / n;
    let second = nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>() / n;
    if second == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let third = nums.iter().map(|v| (v - mean).powi(3)).sum::<f64>() / n;
    Ok(Variant::Float(third / second.powf(1.5)))
}

pub(super) fn func_kurt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = numeric_args(args, cells, "KURT")?;
    if nums.len() < 4 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let n = nums.len() as f64;
    let mean = nums.iter().sum::<f64>() / n;
    let sum_sq = nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>();
    if sum_sq == 0.0 {
        return Err("KURT: standard deviation is zero".into());
    }
    let s = (sum_sq / (n - 1.0)).sqrt();
    let sum_fourth = nums.iter().map(|v| ((v - mean) / s).powi(4)).sum::<f64>();
    let result = n * (n + 1.0) / ((n - 1.0) * (n - 2.0) * (n - 3.0)) * sum_fourth
        - 3.0 * (n - 1.0).powi(2) / ((n - 2.0) * (n - 3.0));
    Ok(Variant::Float(result))
}

pub(super) fn pseudo_rand() -> f64 {
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .subsec_nanos() as u64;
    let x = nanos
        .wrapping_mul(6364136223846793005)
        .wrapping_add(1442695040888963407);
    (x >> 11) as f64 / ((1u64 << 53) as f64)
}

pub(super) fn func_rand(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if !args.is_empty() {
        return Err("RAND takes no arguments".into());
    }
    Ok(Variant::Float(pseudo_rand()))
}

pub(super) fn func_randbetween(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("RANDBETWEEN requires 2 arguments".into());
    }
    let lo = to_float(&evaluate(&args[0], cells)?)? as i64;
    let hi = to_float(&evaluate(&args[1], cells)?)? as i64;
    if lo > hi {
        return Err("RANDBETWEEN: bottom > top".into());
    }
    let range = (hi - lo + 1) as f64;
    Ok(Variant::Integer(lo + (pseudo_rand() * range) as i64))
}

/// Text, logical values and blanks count as 0, even text that reads as a
/// number.
pub(super) fn sumproduct_number(value: &Variant) -> f64 {
    match value {
        Variant::Float(f) => *f,
        Variant::Integer(n) => *n as f64,
        Variant::Date(d) => *d as f64,
        value => as_f64(value).unwrap_or(0.0),
    }
}

pub(super) fn func_sumproduct(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("SUMPRODUCT requires at least 1 argument".into());
    }
    // Text, logical values and blanks count as 0, even text that reads as a
    // number; an error value is the result.
    // The products so far, one per position of the first argument. Each
    // further argument is multiplied into them as it is read.
    let mut products: Vec<f64> = Vec::new();
    for (position, arg) in args.iter().enumerate() {
        // Ranges that several formulas read are kept as numbers.
        if let Some(values) = range_cache::numbers(cells, arg) {
            if position == 0 {
                products.extend_from_slice(&values);
            } else {
                for (product, value) in products.iter_mut().zip(values.iter()) {
                    *product *= value;
                }
                for product in products.iter_mut().skip(values.len()) {
                    *product *= 0.0;
                }
            }
            continue;
        }
        let mut at = 0;
        let mut error = None;
        let mut take = |value: &Variant| {
            if let Variant::Error(e) = value {
                error.get_or_insert_with(|| e.clone());
            }
            if position == 0 {
                products.push(sumproduct_number(value));
            } else if let Some(product) = products.get_mut(at) {
                *product *= sumproduct_number(value);
            }
            at += 1;
        };
        // A plain range is read in place, without copying its values first.
        if let Some(((r1, c1), (r2, c2))) = plain_range(arg) {
            for_each_in_rows(cells, (r1, c1), (r2, c2), &mut take);
        } else {
            flatten_values(collect_values(arg, cells)?)
                .iter()
                .for_each(&mut take);
        }
        if let Some(error) = error {
            return Ok(Variant::Error(error));
        }
        // A shorter array counts as zeros past its end.
        for product in products.iter_mut().skip(at) {
            *product *= 0.0;
        }
    }
    let sum: f64 = products.iter().sum();
    Ok(as_integer_if_whole(sum))
}

pub(super) fn func_trunc(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("TRUNC requires 1 or 2 arguments".into());
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let digits = if args.len() == 2 {
        to_float(&evaluate(&args[1], cells)?)? as i32
    } else {
        0
    };
    let mult = 10_f64.powi(digits);
    let scaled = sig15(sig15(num) * mult);
    if !scaled.is_finite() {
        return Ok(as_integer_if_whole(num));
    }
    Ok(as_integer_if_whole(scaled.trunc() / mult))
}

pub(super) fn func_aggregate(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 {
        return Err("AGGREGATE requires at least 3 arguments".into());
    }
    let fn_num = to_float(&evaluate(&args[0], cells)?)? as u32;
    let options = match aggregate_option(&args[1], cells) {
        Ok(options) => options,
        Err(_) => return Ok(Variant::Error(ExcelError::Value)),
    };
    let rest = &args[2..];
    // Options 0-3 ignore nested SUBTOTAL/AGGREGATE; options 2, 3, 6, 7
    // ignore worksheet errors; options 1, 3, 5, 7 ignore hidden rows (when
    // the host supplies them, see `HiddenRows`).
    let ignore_nested = options < 4;
    let ignore_errors = matches!(options, 2 | 3 | 6 | 7);
    let skip = if options % 2 == 1 {
        RowSkip::Hidden
    } else {
        RowSkip::None
    };
    let mut values = collect_aggregate_values(rest, cells, ignore_nested, skip)?;
    if !ignore_errors
        && let Some(error) = values.iter().find_map(|value| match value {
            Variant::Error(error) => Some(error.clone()),
            _ => None,
        })
    {
        return Ok(Variant::Error(error));
    }
    if ignore_errors {
        values.retain(|value| !matches!(value, Variant::Error(_)));
    }
    let nums: Vec<f64> = values.iter().filter_map(as_f64).collect();
    let aggregate_nums = |expr: &FormulaExpr| -> Result<Vec<f64>, String> {
        Ok(
            collect_aggregate_values(std::slice::from_ref(expr), cells, ignore_nested, skip)?
                .into_iter()
                .filter_map(|value| match value {
                    Variant::Error(_) if ignore_errors => None,
                    Variant::Integer(number) => Some(number as f64),
                    Variant::Float(number) => Some(number),
                    _ => None,
                })
                .collect(),
        )
    };
    if let 1..=11 = fn_num % 100 {
        return reduce_values("AGGREGATE", fn_num % 100, &values, &nums);
    }
    match fn_num % 100 {
        12 => {
            // MEDIAN
            let mut s = nums.clone();
            s.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
            if s.is_empty() {
                return Err("AGGREGATE: no values".into());
            }
            let mid = s.len() / 2;
            let r = if s.len().is_multiple_of(2) {
                (s[mid - 1] + s[mid]) / 2.0
            } else {
                s[mid]
            };
            Ok(as_integer_if_whole(r))
        }
        13 => {
            if nums.is_empty() {
                return Err("AGGREGATE: no values".into());
            }
            let mut frequencies = HashMap::new();
            for value in nums {
                *frequencies.entry(value.to_bits()).or_insert(0_usize) += 1;
            }
            let maximum = frequencies.values().copied().max().unwrap_or(0);
            if maximum < 2 {
                // like MODE.SNGL: no value repeats, so there is no mode
                return Ok(Variant::Error(ExcelError::NA));
            }
            frequencies
                .into_iter()
                .filter_map(|(value, count)| (count == maximum).then_some(f64::from_bits(value)))
                .reduce(f64::min)
                .map(as_integer_if_whole)
                .ok_or_else(|| "AGGREGATE: no mode".into())
        }
        14 | 15 => {
            if rest.len() != 2 {
                return Err("AGGREGATE LARGE/SMALL requires ref and k".into());
            }
            let mut data = aggregate_nums(&rest[0])?;
            let k = to_float(&evaluate(&rest[1], cells)?)?;
            if !k.is_finite() || k.fract() != 0.0 || k < 1.0 || k > data.len() as f64 {
                return Ok(Variant::Error(ExcelError::Num));
            }
            data.sort_by(|left, right| left.partial_cmp(right).unwrap_or(Ordering::Equal));
            let index = k as usize - 1;
            Ok(as_integer_if_whole(if fn_num % 100 == 14 {
                data[data.len() - 1 - index]
            } else {
                data[index]
            }))
        }
        16..=19 => {
            if rest.len() != 2 {
                return Err("AGGREGATE percentile mode requires ref and k".into());
            }
            let data = aggregate_nums(&rest[0])?;
            let k = to_float(&evaluate(&rest[1], cells)?)?;
            match fn_num % 100 {
                16 => percentile_value(data, k, false),
                // QUARTILE takes a whole quart: 2.7 is the median
                17 => percentile_value(data, k.trunc() / 4.0, false),
                18 => percentile_value(data, k, true),
                19 => percentile_value(data, k.trunc() / 4.0, true),
                _ => unreachable!(),
            }
        }
        20 | 21 => {
            if !(2..=3).contains(&rest.len()) {
                return Err(
                    "AGGREGATE PERCENTRANK requires ref, x, and optional significance".into(),
                );
            }
            let mut data = aggregate_nums(&rest[0])?;
            let x = to_float(&evaluate(&rest[1], cells)?)?;
            let significance = if rest.len() == 3 {
                to_float(&evaluate(&rest[2], cells)?)?
            } else {
                3.0
            };
            if !significance.is_finite() || significance < 0.0 || significance.fract() != 0.0 {
                return Err("AGGREGATE: invalid significance".into());
            }
            if data.is_empty() || !x.is_finite() {
                return Err("AGGREGATE: invalid percent rank input".into());
            }
            data.sort_by(|left, right| left.partial_cmp(right).unwrap_or(Ordering::Equal));
            if x < data[0] || x > data[data.len() - 1] {
                return Err("AGGREGATE: x is out of range".into());
            }
            let upper = data.partition_point(|value| *value <= x);
            let rank = if upper == 0 {
                1.0
            } else if upper == data.len() {
                data.len() as f64
            } else {
                let high = data[upper];
                let low = data[upper - 1];
                upper as f64
                    + if high == low {
                        0.0
                    } else {
                        (x - low) / (high - low)
                    }
            };
            let normalized = if fn_num % 100 == 20 {
                if data.len() == 1 {
                    0.0
                } else {
                    (rank - 1.0) / (data.len() - 1) as f64
                }
            } else {
                rank / (data.len() as f64 + 1.0)
            };
            let multiplier = 10_f64.powf(significance);
            Ok(Variant::Float(
                (normalized * multiplier).round() / multiplier,
            ))
        }
        n => Err(format!("AGGREGATE: unsupported function_num {}", n)),
    }
}
