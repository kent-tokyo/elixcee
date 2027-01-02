//! Statistical and conditional aggregates.

use super::*;

// ── Statistical ───────────────────────────────────────────────────────────────

pub(super) fn func_countif(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("COUNTIF requires 2 arguments".into());
    }
    if let Some((offsets, _)) = range_cache::matching(&[(&args[0], &args[1])], None, cells)? {
        return Ok(Variant::Integer(offsets.len() as i64));
    }
    let vals = flatten_values(collect_values(&args[0], cells)?);
    let count = |crit: &Variant| {
        let pcrit = parse_criteria(crit);
        Variant::Integer(vals.iter().filter(|v| matches_parsed(v, &pcrit)).count() as i64)
    };
    // `COUNTIF(A:A, {"x","y"})` gives one count per criterion, as in Excel.
    match evaluate(&args[1], cells)? {
        Variant::Array(items) => {
            if items.len().saturating_mul(vals.len()) > MAX_PAIR_WORK {
                return Ok(Variant::Error(ExcelError::Num));
            }
            let mut counts = Vec::with_capacity(items.len());
            for item in &items {
                check_formula_deadline()?;
                counts.push(count(item));
            }
            Ok(Variant::Array(counts.into()))
        }
        crit => Ok(count(&crit)),
    }
}

pub(super) fn func_sumif(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("SUMIF requires 2 or 3 arguments".into());
    }
    let sum_range = args.get(2).unwrap_or(&args[0]);
    if let Some((offsets, Some(area))) =
        range_cache::matching(&[(&args[0], &args[1])], Some(sum_range), cells)?
    {
        return sum_at(&offsets, area, cells);
    }
    if let Some(result) = sumif_over_cells(args, cells)? {
        return Ok(result);
    }
    let range_vals = flatten_values(collect_values(&args[0], cells)?);
    let pcrit = parse_criteria(&evaluate(&args[1], cells)?);
    let total: f64 = if args.len() == 3 {
        let sum_vals = flatten_values(collect_values(&args[2], cells)?);
        let mut total = 0.0;
        for (rv, sv) in range_vals.iter().zip(sum_vals.iter()) {
            if matches_parsed(rv, &pcrit) {
                if let Variant::Error(error) = sv {
                    return Ok(Variant::Error(error.clone()));
                }
                if let Some(value) = as_f64(sv) {
                    total += value;
                }
            }
        }
        total
    } else {
        // 2-arg: criteria range = sum range — avoid cloning range_vals
        let mut total = 0.0;
        for value in &range_vals {
            if matches_parsed(value, &pcrit) {
                if let Variant::Error(error) = value {
                    return Ok(Variant::Error(error.clone()));
                }
                if let Some(number) = as_f64(value) {
                    total += number;
                }
            }
        }
        total
    };
    Ok(as_integer_if_whole(total))
}

/// Sums the cells of `area` at `offsets`, stopping at the first error value.
fn sum_at(offsets: &[u32], area: range_cache::Area, cells: &CellMap) -> Result<Variant, String> {
    let mut total = 0.0;
    for &offset in offsets {
        let Some(value) = range_cache::value_at(cells, area, offset) else {
            continue;
        };
        if let Variant::Error(error) = value {
            return Ok(Variant::Error(error.clone()));
        }
        if let Some(number) = as_f64(value) {
            total += number;
        }
    }
    Ok(as_integer_if_whole(total))
}

/// The `(range, criteria)` pairs starting at `args[from]`.
pub(super) fn criteria_pairs(
    args: &[FormulaExpr],
    from: usize,
) -> Vec<(&FormulaExpr, &FormulaExpr)> {
    args[from..]
        .as_chunks::<2>()
        .0
        .iter()
        .map(|[range, criteria]| (range, criteria))
        .collect()
}

/// `SUMIF` over two plain ranges, reading the cells in place instead of
/// copying both ranges first. `None` for any other argument shape.
fn sumif_over_cells(args: &[FormulaExpr], cells: &CellMap) -> Result<Option<Variant>, String> {
    let bounds = |expr: &FormulaExpr| match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            let (top, left) = (*r1.min(r2), *c1.min(c2));
            let (bottom, right) = (*r1.max(r2), *c1.max(c2));
            let size = u64::from(bottom - top + 1) * u64::from(right - left + 1);
            (size <= 1_000_000).then_some((top, left, bottom, right))
        }
        _ => None,
    };
    let Some(range) = bounds(&args[0]) else {
        return Ok(None);
    };
    // The sum range starts at its first cell and takes the criteria range's
    // shape, whatever size was written.
    let sum = match args.get(2) {
        Some(expr) => {
            let (top, left) = match expr {
                FormulaExpr::Range { c1, r1, c2, r2, .. } => (*r1.min(r2), *c1.min(c2)),
                FormulaExpr::CellRef { col, row, .. } => (*row, *col),
                _ => return Ok(None),
            };
            (top, left)
        }
        None => (range.0, range.1),
    };
    let criteria = parse_criteria(&evaluate(&args[1], cells)?);
    let empty = Variant::Empty;
    let mut total = 0.0;
    for row in 0..=range.2 - range.0 {
        for col in 0..=range.3 - range.1 {
            let tested = cell_ref(cells, range.0 + row, range.1 + col).unwrap_or(&empty);
            if !matches_parsed(tested, &criteria) {
                continue;
            }
            let added = cell_ref(cells, sum.0 + row, sum.1 + col).unwrap_or(&empty);
            if let Variant::Error(error) = added {
                return Ok(Some(Variant::Error(error.clone())));
            }
            if let Some(number) = as_f64(added) {
                total += number;
            }
        }
    }
    Ok(Some(as_integer_if_whole(total)))
}

pub(super) fn func_sumifs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return Err("SUMIFS requires sum_range then pairs of (range,criteria)".into());
    }
    if let Some((offsets, Some(area))) =
        range_cache::matching(&criteria_pairs(args, 1), Some(&args[0]), cells)?
    {
        return sum_at(&offsets, area, cells);
    }
    let sum_vals = flatten_values(collect_values(&args[0], cells)?);
    let sum_shape = expression_shape(&args[0], cells)?;
    let n = sum_vals.len();
    let mut mask = vec![true; n];
    let mut i = 1;
    while i + 1 < args.len() {
        if ensure_same_shape(sum_shape, &args[i], cells, "SUMIFS").is_err() {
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
    let mut total = 0.0;
    for (index, value) in sum_vals.iter().enumerate() {
        if mask[index] {
            if let Variant::Error(error) = value {
                return Ok(Variant::Error(error.clone()));
            }
            if let Ok(number) = to_float(value) {
                total += number;
            }
        }
    }
    Ok(as_integer_if_whole(total))
}

pub(super) fn func_countifs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return Err("COUNTIFS requires pairs of (range,criteria)".into());
    }
    if let Some((offsets, _)) = range_cache::matching(&criteria_pairs(args, 0), None, cells)? {
        return Ok(Variant::Integer(offsets.len() as i64));
    }
    let first_shape = expression_shape(&args[0], cells)?;
    let mut ranges = Vec::new();
    let mut criteria = Vec::new();
    let mut i = 0;
    while i + 1 < args.len() {
        if i > 0 && ensure_same_shape(first_shape, &args[i], cells, "COUNTIFS").is_err() {
            return Ok(Variant::Error(ExcelError::Value));
        }
        ranges.push(flatten_values(collect_values(&args[i], cells)?));
        criteria.push(evaluate(&args[i + 1], cells)?);
        i += 2;
    }
    let count = |picks: &[&Variant]| -> i64 {
        let n = ranges[0].len();
        let mut mask = vec![true; n];
        for (range_vals, crit) in ranges.iter().zip(picks) {
            let parsed = parse_criteria(crit);
            for (j, rv) in range_vals.iter().enumerate() {
                if j < n && !matches_parsed(rv, &parsed) {
                    mask[j] = false;
                }
            }
        }
        mask.iter().filter(|&&b| b).count() as i64
    };
    // An array criterion (`COUNTIFS(A:A, {"x","y"})`) gives one count per
    // element, as in Excel; `SUM(COUNTIFS(...))` then adds them up.
    let array_len = criteria
        .iter()
        .filter_map(|c| match c {
            Variant::Array(items) => Some(items.len()),
            _ => None,
        })
        .max();
    match array_len {
        None => {
            let picks: Vec<&Variant> = criteria.iter().collect();
            Ok(Variant::Integer(count(&picks)))
        }
        Some(len) => {
            let mut out = Vec::with_capacity(len);
            for k in 0..len {
                let picks: Vec<&Variant> = criteria
                    .iter()
                    .map(|c| match c {
                        Variant::Array(items) => items.get(k).unwrap_or(&Variant::Empty),
                        other => other,
                    })
                    .collect();
                out.push(Variant::Integer(count(&picks)));
            }
            Ok(Variant::Array(out.into()))
        }
    }
}

pub(super) fn func_median(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("MEDIAN requires at least 1 argument".into());
    }
    let mut nums = match collect_numeric_values_with_errors(args, cells) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
    let mid = nums.len() / 2;
    let result = if nums.len().is_multiple_of(2) {
        (nums[mid - 1] + nums[mid]) / 2.0
    } else {
        nums[mid]
    };
    Ok(as_integer_if_whole(result))
}

pub(super) fn func_mode_mult(
    args: &[FormulaExpr],
    cells: &CellMap,
    spill: bool,
) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("MODE.MULT requires at least 1 argument".into());
    }
    let vals: Vec<f64> = collect_all(args, cells)?
        .into_iter()
        .filter_map(|v| match v {
            Variant::Integer(n) => Some(n as f64),
            Variant::Float(f) => Some(f),
            _ => None,
        })
        .collect();
    if vals.is_empty() {
        return Err("MODE.MULT: no numeric values".into());
    }
    // counts in order of first appearance: Excel returns the tied modes in
    // the order they first occur
    let mut counts: Vec<(f64, usize)> = Vec::new();
    let mut index = std::collections::HashMap::new();
    for &v in &vals {
        // -0.0 and 0.0 are the same number; NaN equals nothing.
        let key = if v == 0.0 { 0 } else { v.to_bits() };
        let at = *index.entry(key).or_insert_with(|| {
            counts.push((v, 0));
            counts.len() - 1
        });
        counts[at].1 += 1;
    }
    let max_freq = counts.iter().map(|(_, count)| *count).max().unwrap_or(0);
    if max_freq < 2 {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let mut modes = counts
        .into_iter()
        .filter(|&(_, count)| count == max_freq)
        .map(|(value, _)| as_integer_if_whole(value));
    if spill {
        Ok(Variant::Array(modes.collect()))
    } else {
        Ok(modes.next().unwrap_or(Variant::Error(ExcelError::NA)))
    }
}

pub(super) fn func_frequency(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("FREQUENCY requires 2 arguments".into());
    }
    let data = collect_numbers(&args[0], cells)?;
    let bins = collect_numbers(&args[1], cells)?;
    if bins.is_empty() {
        return Ok(Variant::Array(
            vec![Variant::Integer(data.len() as i64)].into(),
        ));
    }
    let mut counts = vec![0_i64; bins.len() + 1];
    if data.len().saturating_mul(bins.len()) > MAX_PAIR_WORK {
        return Ok(Variant::Error(ExcelError::Num));
    }
    for (i, value) in data.into_iter().enumerate() {
        if i % 1024 == 0 {
            check_formula_deadline()?;
        }
        let bucket = bins
            .iter()
            .position(|bin| value <= *bin)
            .unwrap_or(bins.len());
        counts[bucket] += 1;
    }
    Ok(Variant::Array(
        counts.into_iter().map(Variant::Integer).collect(),
    ))
}

pub(super) fn func_prob(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(3..=4).contains(&args.len()) {
        return Err("PROB requires 3 or 4 arguments".into());
    }
    let values = collect_values(&args[0], cells)?
        .into_iter()
        .filter_map(|value| as_f64(&value))
        .collect::<Vec<_>>();
    let probabilities = collect_values(&args[1], cells)?
        .into_iter()
        .filter_map(|value| as_f64(&value))
        .collect::<Vec<_>>();
    if values.is_empty() || values.len() != probabilities.len() {
        return Err("PROB: value and probability arrays must have equal non-zero length".into());
    }
    if probabilities
        .iter()
        .any(|probability| !probability.is_finite() || *probability < 0.0)
        || probabilities.iter().sum::<f64>() > 1.0 + 1e-12
    {
        return Err("PROB: probabilities must be non-negative and sum to at most 1".into());
    }
    let lower = to_float(&evaluate(&args[2], cells)?)?;
    let upper = if args.len() == 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        lower
    };
    if !lower.is_finite() || !upper.is_finite() || lower > upper {
        return Err("PROB: invalid lower or upper limit".into());
    }
    Ok(as_integer_if_whole(
        values
            .iter()
            .zip(probabilities)
            .filter(|(value, _)| **value >= lower && **value <= upper)
            .map(|(_, probability)| probability)
            .sum(),
    ))
}

pub(super) fn func_product(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("PRODUCT requires at least 1 argument".into());
    }
    // Excel counts numeric text and logical values supplied directly to
    // PRODUCT, but ignores those same non-numeric types in a reference.
    let values = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    // Of nothing it is 0, not the empty product.
    if values.is_empty() {
        return Ok(Variant::Integer(0));
    }
    let product: f64 = values.into_iter().fold(1.0, |acc, x| acc * x);
    Ok(as_integer_if_whole(product))
}

pub(super) fn func_rank(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("RANK requires 2 or 3 arguments".into());
    }
    let num = match evaluate(&args[0], cells)? {
        error @ Variant::Error(_) => return Ok(error),
        value => to_float(&value)?,
    };
    if let Some(sorted) = range_cache::sorted_numbers(cells, &args[1]) {
        if !sorted.contains(&num) {
            return Ok(Variant::Error(ExcelError::NA));
        }
        let ascending = args.len() == 3 && to_float(&evaluate(&args[2], cells)?)? != 0.0;
        let before = if ascending {
            sorted.partition_point(|&v| v < num)
        } else {
            sorted.len() - sorted.partition_point(|&v| v <= num)
        };
        return Ok(Variant::Integer(before as i64 + 1));
    }
    let vals: Vec<f64> = collect_values(&args[1], cells)?
        .iter()
        .filter_map(as_f64)
        .collect();
    let asc = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)? != 0.0
    } else {
        false
    };
    if !vals.contains(&num) {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let rank = if asc {
        vals.iter().filter(|&&v| v < num).count() + 1
    } else {
        vals.iter().filter(|&&v| v > num).count() + 1
    };
    Ok(Variant::Integer(rank as i64))
}

pub(super) fn func_rank_avg(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("RANK.AVG requires 2 or 3 arguments".into());
    }
    let num = to_float(&evaluate(&args[0], cells)?)?;
    let vals: Vec<f64> = collect_values(&args[1], cells)?
        .iter()
        .filter_map(as_f64)
        .collect();
    if vals.is_empty() {
        return Err("RANK.AVG: no numeric values".into());
    }
    let asc = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)? != 0.0
    } else {
        false
    };
    let before = if asc {
        vals.iter().filter(|&&value| value < num).count()
    } else {
        vals.iter().filter(|&&value| value > num).count()
    };
    let ties = vals.iter().filter(|&&value| value == num).count();
    if ties == 0 {
        return Ok(Variant::Error(ExcelError::NA));
    }
    Ok(as_integer_if_whole(
        before as f64 + (ties as f64 + 1.0) / 2.0,
    ))
}

// ── Conditional ───────────────────────────────────────────────────────────────

pub(super) fn func_ifs(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return Err("IFS requires an even number of arguments".into());
    }
    // Keep the scalar path lazy: Excel callers commonly use IFS to guard a
    // branch that would otherwise produce an error.  Only materialize all
    // branches when at least one condition is a dynamic array.
    let mut conditions = Vec::with_capacity(args.len() / 2);
    let mut array_len = None;
    for condition in args.iter().step_by(2) {
        let value = evaluate(condition, cells)?;
        let length = match &value {
            Variant::Array(values) => Some(values.len()),
            Variant::VbaArray(array) => Some(array.elements.len()),
            _ => None,
        };
        if let Some(length) = length {
            array_len = Some(array_len.unwrap_or(0).max(length));
        }
        conditions.push(value);
    }
    let Some(array_len) = array_len else {
        let mut i = 0;
        while i + 1 < args.len() {
            if is_truthy(&conditions[i / 2]) {
                return evaluate(&args[i + 1], cells);
            }
            i += 2;
        }
        return Err("IFS: no condition matched".into());
    };

    let as_values = |value: Variant| match value {
        Variant::Array(values) => values,
        Variant::VbaArray(array) => array.elements.into(),
        scalar => vec![scalar].into(),
    };
    let branches: Vec<ThinVec<Variant>> = args
        .iter()
        .skip(1)
        .step_by(2)
        .map(|branch| evaluate(branch, cells).map(as_values))
        .collect::<Result<_, _>>()?;
    let value_at = |values: &[Variant], index: usize| -> Result<Variant, ExcelError> {
        if values.len() == 1 {
            Ok(values[0].clone())
        } else if values.len() == array_len {
            Ok(values[index].clone())
        } else {
            Err(ExcelError::Value)
        }
    };
    let mut result = Vec::with_capacity(array_len);
    for index in 0..array_len {
        let mut matched = false;
        let mut condition_error = None;
        for (condition, branch) in conditions.iter().zip(branches.iter()) {
            let condition_value = match condition {
                Variant::Array(values) => value_at(values, index),
                Variant::VbaArray(array) => value_at(&array.elements, index),
                scalar => Ok(scalar.clone()),
            };
            let condition_value = match condition_value {
                Ok(value) => value,
                Err(error) => return Ok(Variant::Error(error)),
            };
            if let Variant::Error(error) = condition_value {
                condition_error = Some(error);
                continue;
            }
            if is_truthy(&condition_value) {
                match value_at(branch, index) {
                    Ok(value) => result.push(value),
                    Err(error) => return Ok(Variant::Error(error)),
                }
                matched = true;
                break;
            }
        }
        if !matched {
            result.push(Variant::Error(condition_error.unwrap_or(ExcelError::NA)));
        }
    }
    Ok(Variant::Array(result.into()))
}
