//! Date helpers, ROW and XLOOKUP.

use super::*;

// ── Date helpers ──────────────────────────────────────────────────────────────
// is_leap/days_in_month/serial_to_ymd moved to elixcee-types (Phase 2A),
// imported near the top of this file; serial_to_ymd_pub (a pure wrapper
// around serial_to_ymd) is dropped now that serial_to_ymd is itself pub.
// date_to_serial below is eval.rs-local and stays.

/// Excel serial date: Jan 1 1900 = 1. Includes the Excel leap-year bug (Feb 29 1900 = 60).
pub(super) fn date_to_serial(y: i32, m: u32, d: u32) -> i64 {
    // Count days from Jan 1 1900 (serial 1)
    let mut serial: i64 = 1;
    for yr in 1900..y {
        serial += if is_leap(yr) { 366 } else { 365 };
    }
    for mo in 1..m {
        serial += days_in_month(y, mo) as i64;
    }
    serial += d as i64 - 1;
    // Excel pretends Feb 29 1900 exists (serial 60, which the day count above
    // already reaches), so only dates after it are +1
    if y > 1900 || (y == 1900 && m > 2) {
        serial += 1;
    }
    serial
}

pub(super) fn today_serial() -> i64 {
    let unix_days = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs()
        / 86400;
    unix_days as i64 + 25569 // 25569 = Excel serial of 1970-01-01
}

/// Day of week from Excel serial: 0=Sun,1=Mon,...,6=Sat (like Excel WEEKDAY default)
pub(super) fn serial_weekday(serial: i64) -> u32 {
    // Serial 1 (Jan 1 1900) was a Monday. (serial - 1 + 1) % 7 gives 0=Mon..6=Sun
    // Shift to 0=Sun: ((serial - 1 + 1) % 7 + 1) % 7
    ((serial % 7 + 6) % 7) as u32 // 0=Sun,1=Mon,...,5=Fri,6=Sat
}

pub(super) fn integer_mode_arg(value: f64, function_name: &str) -> Result<u32, String> {
    if !value.is_finite() || value.fract() != 0.0 || value < 0.0 || value > u32::MAX as f64 {
        return Err(format!("{function_name}: return_type must be an integer"));
    }
    Ok(value as u32)
}

pub(super) fn normalize_date_components(
    year_value: f64,
    month_value: f64,
    day_value: f64,
) -> Result<Variant, String> {
    if !year_value.is_finite() || !month_value.is_finite() || !day_value.is_finite() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let mut year = year_value.trunc() as i64;
    // Excel interprets 0..99 as 1900..1999 for DATE arguments.
    if (0..=1899).contains(&year) {
        year += 1900;
    }
    if !(1900..=9999).contains(&year) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let month_index = month_value.trunc() as i64 - 1;
    let normalized_year = year + month_index.div_euclid(12);
    if !(1900..=9999).contains(&normalized_year) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let normalized_month = month_index.rem_euclid(12) as u32 + 1;
    let first_day = date_to_serial(normalized_year as i32, normalized_month, 1);
    let serial = first_day
        .checked_add(day_value.trunc() as i64 - 1)
        .ok_or_else(|| "DATE: serial overflow".to_string())?;
    if serial < 1 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Date(serial))
}

pub(super) fn english_month_number(token: &str) -> Option<f64> {
    match token.trim().to_ascii_lowercase().as_str() {
        "jan" | "january" => Some(1.0),
        "feb" | "february" => Some(2.0),
        "mar" | "march" => Some(3.0),
        "apr" | "april" => Some(4.0),
        "may" => Some(5.0),
        "jun" | "june" => Some(6.0),
        "jul" | "july" => Some(7.0),
        "aug" | "august" => Some(8.0),
        "sep" | "sept" | "september" => Some(9.0),
        "oct" | "october" => Some(10.0),
        "nov" | "november" => Some(11.0),
        "dec" | "december" => Some(12.0),
        _ => None,
    }
}

pub(super) fn func_date(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("DATE requires 3 arguments".into());
    }
    let year_value = to_float(&evaluate(&args[0], cells)?)?;
    let month_value = to_float(&evaluate(&args[1], cells)?)?;
    let day_value = to_float(&evaluate(&args[2], cells)?)?;
    // Excel counts 1900-02-29, a day that never was.
    match (year_value.trunc(), month_value.trunc(), day_value.trunc()) {
        (y, m, 29.0) if (y == 1900.0 || y == 0.0) && m == 2.0 => Ok(Variant::Date(60)),
        (y, m, 0.0) if (y == 1900.0 || y == 0.0) && m == 1.0 => Ok(Variant::Date(0)),
        _ => normalize_date_components(year_value, month_value, day_value),
    }
}

pub(super) fn func_today(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if !args.is_empty() {
        return Err("TODAY takes no arguments".into());
    }
    Ok(Variant::Date(today_serial()))
}

pub(super) fn func_eomonth(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("EOMONTH requires 2 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let months = to_float(&evaluate(&args[1], cells)?)? as i32;
    let (mut y, mut m, _) = serial_to_ymd(start);
    let total = (m as i32 - 1) + months;
    let offset_y = total.div_euclid(12);
    let nm = (total.rem_euclid(12) + 1) as u32;
    y += offset_y;
    m = nm;
    let last_day = days_in_month(y, m);
    Ok(Variant::Date(date_to_serial(y, m, last_day)))
}

pub(super) fn func_networkdays(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("NETWORKDAYS requires 2 or 3 arguments".into());
    }
    let start = to_float(&evaluate(&args[0], cells)?)? as i64;
    let end = to_float(&evaluate(&args[1], cells)?)? as i64;
    let holidays: std::collections::HashSet<i64> = if args.len() == 3 {
        collect_values(&args[2], cells)?
            .iter()
            .filter_map(|v| to_float(v).ok().map(|f| f as i64))
            .collect()
    } else {
        std::collections::HashSet::new()
    };
    let (lo, hi, sign) = if start <= end {
        (start, end, 1i64)
    } else {
        (end, start, -1)
    };
    if hi.saturating_sub(lo) > MAX_DAY_SPAN {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let weekend = [false, false, false, false, false, true, true]; // Sat, Sun
    Ok(Variant::Integer(
        count_workdays(lo, hi, &weekend, &holidays) * sign,
    ))
}

// ── ROW ───────────────────────────────────────────────────────────────────────

pub(super) fn func_row(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    match args.first() {
        None => Ok(Variant::Integer(caller_cell().0 as i64)),
        Some(FormulaExpr::CellRef { row, .. }) => Ok(Variant::Integer(sheet_row(*row))),
        Some(FormulaExpr::Range { r1, .. }) => Ok(Variant::Integer(sheet_row(*r1))),
        Some(FormulaExpr::FuncCall { name, args }) if name == "INDIRECT" => {
            Ok(match super::lambda::indirect_target(args, cells)? {
                Some((((r1, _), (r2, _)), _)) => Variant::Integer(i64::from(r1.min(r2))),
                None => Variant::Error(ExcelError::Ref),
            })
        }
        Some(other) => {
            evaluate(other, cells)?;
            Ok(Variant::Integer(1))
        }
    }
}

/// A reference's row on its own sheet: workbook recalculation stacks the
/// sheets `SHEET_ROW_STRIDE` rows apart.
pub(super) fn sheet_row(row: u32) -> i64 {
    (row % crate::formula::workbook::SHEET_ROW_STRIDE) as i64
}

pub(super) fn func_rows(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ROWS requires 1 argument".into());
    }
    let rows = formula_array_dimensions(&args[0], cells)?.map_or(1, |(rows, _)| rows);
    Ok(Variant::Integer(rows as i64))
}

/// Return the known two-dimensional shape of a reference or a bounded array
/// constructor. Flat `Variant::Array` values intentionally remain unknown:
/// their producer may have lost shape metadata, so guessing would make
/// ROWS/COLUMNS silently report a false dimension.
pub(super) fn formula_array_dimensions(
    expr: &FormulaExpr,
    cells: &CellMap,
) -> Result<Option<(u32, u32)>, String> {
    if let Some((rows, cols)) = array_literal_shape(expr) {
        return Ok(Some((rows as u32, cols as u32)));
    }
    match expr {
        FormulaExpr::Range { r1, r2, c1, c2, .. } => Ok(Some((
            r2.saturating_sub(*r1).saturating_add(1),
            c2.saturating_sub(*c1).saturating_add(1),
        ))),
        FormulaExpr::CellRef { .. } => Ok(Some((1, 1))),
        FormulaExpr::FuncCall { name, args } if name == "OFFSET" => {
            Ok(offset_reference(args, cells)
                .ok()
                .and_then(|(_, _, height, width)| {
                    Some((u32::try_from(height).ok()?, u32::try_from(width).ok()?))
                }))
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("SEQUENCE") => {
            if args.is_empty() || args.len() > 4 {
                return Err("SEQUENCE requires 1 to 4 arguments".into());
            }
            let dimension = |arg: &FormulaExpr| -> Result<u32, String> {
                let value = to_float(&evaluate(arg, cells)?)?;
                if !value.is_finite() || value.fract() != 0.0 || value <= 0.0 {
                    return Err("SEQUENCE dimensions must be positive integers".into());
                }
                if value > u32::MAX as f64 {
                    return Err("SEQUENCE dimension is too large".into());
                }
                Ok(value as u32)
            };
            let rows = dimension(&args[0])?;
            let columns = args.get(1).map(dimension).transpose()?.unwrap_or(1);
            Ok(Some((rows, columns)))
        }
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("TRANSPOSE") && args.len() == 1 =>
        {
            Ok(formula_array_dimensions(&args[0], cells)?.map(|(rows, columns)| (columns, rows)))
        }
        FormulaExpr::FuncCall { name, args } if name.eq_ignore_ascii_case("ANCHORARRAY") => {
            match anchor_formula(args, cells) {
                Some(inner) if ANCHOR_DEPTH.with(|d| d.get()) < 16 => {
                    ANCHOR_DEPTH.with(|d| d.set(d.get() + 1));
                    let dims = formula_array_dimensions(&inner, cells);
                    ANCHOR_DEPTH.with(|d| d.set(d.get() - 1));
                    dims
                }
                _ => Ok(None),
            }
        }
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("BYROW") && !args.is_empty() =>
        {
            Ok(formula_array_dimensions(&args[0], cells)?.map(|(rows, _)| (rows, 1)))
        }
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("BYCOL") && !args.is_empty() =>
        {
            Ok(formula_array_dimensions(&args[0], cells)?.map(|(_, columns)| (1, columns)))
        }
        _ => Ok(None),
    }
}

// ── XLOOKUP ───────────────────────────────────────────────────────────────────

pub(crate) fn xlookup_binary_index(
    lookup: &[Variant],
    key: &Variant,
    ascending: bool,
    match_mode: i32,
) -> Result<Option<usize>, String> {
    if lookup.is_empty() {
        return Ok(None);
    }
    let ordering = |value: &Variant| -> Result<Ordering, String> {
        let cmp = variant_cmp(value, key)?;
        Ok(if ascending { cmp } else { cmp.reverse() })
    };

    // Lower bound in the requested sort order: the first value >= key.
    let (mut lo, mut hi) = (0usize, lookup.len());
    while lo < hi {
        let mid = lo + (hi - lo) / 2;
        if matches!(ordering(&lookup[mid])?, Ordering::Less) {
            lo = mid + 1;
        } else {
            hi = mid;
        }
    }
    let lower = lo;
    let is_exact = lower < lookup.len() && variant_eq(&lookup[lower], key);
    let index = match match_mode {
        0 => is_exact.then_some(lower),
        -1 => {
            if is_exact {
                Some(lower)
            } else if ascending {
                lower.checked_sub(1)
            } else {
                // In descending order, the first value at the lower bound
                // is the next smaller numeric value.
                Some(lower).filter(|&i| i < lookup.len())
            }
        }
        1 => {
            if is_exact {
                Some(lower)
            } else if ascending {
                Some(lower).filter(|&i| i < lookup.len())
            } else {
                lower.checked_sub(1)
            }
        }
        mode => return Err(format!("XLOOKUP: unsupported match_mode {}", mode)),
    };
    Ok(index)
}

pub(super) fn validate_lookup_sorted(lookup: &[Variant], ascending: bool) -> Result<bool, String> {
    for pair in lookup.windows(2) {
        let order = variant_cmp(&pair[0], &pair[1])?;
        if (ascending && order == Ordering::Greater) || (!ascending && order == Ordering::Less) {
            return Ok(false);
        }
    }
    Ok(true)
}

/// Ordering class for XLOOKUP/XMATCH approximate matching: Excel only
/// compares a key against lookup values of the same kind (numbers with
/// numbers, text with text, booleans with booleans) and skips the rest.
pub(super) fn approximate_cmp(left: &Variant, right: &Variant) -> Option<Ordering> {
    let number = |v: &Variant| match v {
        Variant::Integer(n) | Variant::Date(n) => Some(*n as f64),
        Variant::Float(f) => Some(*f),
        _ => None,
    };
    match (left, right) {
        (Variant::Str(a), Variant::Str(b)) => Some(a.to_lowercase().cmp(&b.to_lowercase())),
        (Variant::Boolean(a), Variant::Boolean(b)) => Some(a.cmp(b)),
        _ => number(left)?.partial_cmp(&number(right)?),
    }
}

/// Linear "exact or next smaller/larger" match (match_mode -1 / 1) shared by
/// XLOOKUP and XMATCH. `order` is the search order (search_mode 1 or -1): an
/// exact match is returned as soon as it is met, and among equally close
/// candidates the first one in search order wins, so search_mode -1 returns
/// the last of several equal values, as Excel does.
pub(super) fn approximate_lookup_index(
    lookup: &[Variant],
    key: &Variant,
    next_larger: bool,
    order: impl Iterator<Item = usize>,
) -> Option<usize> {
    let wanted = if next_larger {
        Ordering::Greater
    } else {
        Ordering::Less
    };
    let mut best: Option<usize> = None;
    for i in order {
        match approximate_cmp(&lookup[i], key) {
            Some(Ordering::Equal) => return Some(i),
            Some(side) if side == wanted => {
                let closer = best.is_none_or(|b| {
                    approximate_cmp(&lookup[i], &lookup[b]) == Some(wanted.reverse())
                });
                if closer {
                    best = Some(i);
                }
            }
            _ => {}
        }
    }
    best
}

/// The first position, or the last with `reverse`, whose value equals `key`
/// in the range `expr`. Repeated lookups over one range are answered from a
/// hash index.
pub(super) fn first_exact(
    expr: &FormulaExpr,
    cells: &CellMap,
    area: &RangeArea,
    key: &Variant,
    reverse: bool,
) -> Option<usize> {
    let hit = |&i: &usize| variant_eq(area.get(cells, i), key);
    if matches!(
        key,
        Variant::Str(_) | Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
    ) && let Some(rect) = range_cache::area_of(expr)
        && let Some(index) = range_cache::index(cells, rect)
        && let Some(candidates) = index.candidates(&ParsedCriteria::Direct(key.clone()))
    {
        let mut offsets = candidates.iter().map(|&offset| offset as usize);
        return if reverse {
            offsets.rev().find(hit)
        } else {
            offsets.find(hit)
        };
    }
    if reverse {
        (0..area.len).rev().find(hit)
    } else {
        (0..area.len).find(hit)
    }
}

pub(super) fn func_xlookup(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 6 {
        return Err("XLOOKUP requires 3 to 6 arguments".into());
    }
    let key = evaluate(&args[0], cells)?;
    // Two plain ranges are read in place until the mode needs a list.
    let areas = RangeArea::of(&args[1]).zip(RangeArea::of(&args[2]));
    let (mut lookup, mut return_arr) = (Vec::new(), Vec::new());
    if let Some((lookup_area, return_area)) = areas {
        if lookup_area.len != return_area.len {
            return Ok(Variant::Error(ExcelError::Value));
        }
    } else {
        lookup = collect_values(&args[1], cells)?;
        return_arr = collect_values(&args[2], cells)?;
        if return_arr.len() != lookup.len() {
            return Ok(Variant::Error(ExcelError::Value));
        }
    }
    let not_found = if args.len() >= 4 {
        Some(evaluate(&args[3], cells)?)
    } else {
        None
    };
    let match_mode = if args.len() >= 5 {
        match lookup_mode(&evaluate(&args[4], cells)?) {
            Ok(mode) => mode,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        0
    };
    let search_mode = if args.len() >= 6 {
        match lookup_mode(&evaluate(&args[5], cells)?) {
            Ok(mode) => mode,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        1
    };

    if let Some((lookup_area, return_area)) = areas {
        // Exact match, first-to-last or last-to-first: stop at the first hit.
        if match_mode == 0 && matches!(search_mode, 1 | -1) {
            let index = first_exact(&args[1], cells, &lookup_area, &key, search_mode == -1);
            return Ok(match index {
                Some(i) => return_area.get(cells, i).clone(),
                None => not_found.unwrap_or(Variant::Error(ExcelError::NA)),
            });
        }
        lookup = collect_values(&args[1], cells)?;
        return_arr = collect_values(&args[2], cells)?;
    }

    if matches!(search_mode, 2 | -2) {
        if match_mode == 2 {
            return Err("XLOOKUP: wildcard match_mode is incompatible with binary search".into());
        }
        match validate_lookup_sorted(&lookup, search_mode == 2) {
            Ok(true) => {}
            Ok(false) => return Ok(Variant::Error(ExcelError::NA)),
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
        let index = xlookup_binary_index(&lookup, &key, search_mode == 2, match_mode)?;
        return Ok(index
            .and_then(|i| return_arr.get(i).cloned())
            .unwrap_or_else(|| not_found.unwrap_or(Variant::Error(ExcelError::NA))));
    }

    let iter: Box<dyn Iterator<Item = usize>> = match search_mode {
        -1 => Box::new((0..lookup.len()).rev()),
        1 => Box::new(0..lookup.len()),
        mode => return Err(format!("XLOOKUP: unsupported search_mode {}", mode)),
    };

    match match_mode {
        0 => {
            for i in iter {
                if variant_eq(&lookup[i], &key) {
                    return Ok(return_arr.get(i).cloned().unwrap_or(Variant::Empty));
                }
            }
        }
        -1 | 1 => {
            if let Some(i) = approximate_lookup_index(&lookup, &key, match_mode == 1, iter) {
                return Ok(return_arr.get(i).cloned().unwrap_or(Variant::Empty));
            }
        }
        2 => {
            let pattern = to_str(&key);
            for i in iter {
                if wildcard_match(&to_str(&lookup[i]), &pattern) {
                    return Ok(return_arr.get(i).cloned().unwrap_or(Variant::Empty));
                }
            }
        }
        m => return Err(format!("XLOOKUP: unsupported match_mode {}", m)),
    }

    Ok(not_found.unwrap_or(Variant::Error(ExcelError::NA)))
}

#[cfg(test)]
mod date_model_tests {
    use super::*;

    #[test]
    fn date_serials_match_the_lean_model() {
        let mut rows = 0;
        for line in include_str!("../date_table.tsv").lines() {
            let f: Vec<i64> = line.split('\t').map(|n| n.parse().unwrap()).collect();
            let (serial, y, m, d) = (f[0], f[1] as i32, f[2] as u32, f[3] as u32);
            assert_eq!(serial_to_ymd(serial), (y, m, d), "serial {serial}");
            assert_eq!(date_to_serial(y, m, d), serial, "{y}-{m}-{d}");
            rows += 1;
        }
        assert_eq!(rows, 3800);
    }
}
