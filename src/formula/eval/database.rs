//! Database functions, TOCOL/TOROW and wrapping.

use super::*;

// ── DGET ─────────────────────────────────────────────────────────────────────

/// Resolve the `field` argument of a database function to an absolute column number.
/// `field` may be a 1-based column index (Integer/Float) or a header name (Str).
pub(super) fn resolve_db_field(
    field_val: &Variant,
    cells: &CellMap,
    c1: u32,
    c2: u32,
    header_row: u32,
) -> Result<u32, String> {
    match field_val {
        Variant::Integer(n) => {
            if *n < 1 {
                return Err("DGET: field index must be >= 1".into());
            }
            Ok(c1 + (*n as u32) - 1)
        }
        Variant::Float(f) => {
            let n = *f as i64;
            if n < 1 {
                return Err("DGET: field index must be >= 1".into());
            }
            Ok(c1 + (n as u32) - 1)
        }
        Variant::Str(s) => (c1..=c2)
            .find(|&c| to_str(&cell_val(cells, header_row, c)).eq_ignore_ascii_case(s))
            .ok_or_else(|| format!("DGET: field '{}' not found in database header", s)),
        _ => Err("DGET: field argument must be a column number or field name string".into()),
    }
}

/// Test whether a single database row satisfies the criteria range.
/// Criteria rows (excluding header) are OR-combined; columns within a row are AND-combined.
/// An empty criteria cell is treated as "match all" (wildcard). `db_range`/`criteria_range`
/// are `(c1, r1, c2, r2)`, matching `require_range`'s own return shape unchanged -- the
/// caller already has both as one tuple each from `require_range`, so this avoids
/// destructuring just to re-pass four scalars each (`db_range`'s own `r2` -- the database's
/// last row -- goes unused here; the caller's own loop bound needs it, this function
/// doesn't).
pub(super) fn db_row_matches_criteria(
    cells: &CellMap,
    data_row: u32,
    db_range: (u32, u32, u32, u32),
    criteria_range: (u32, u32, u32, u32),
) -> bool {
    let (db_c1, db_header_row, db_c2, _db_r2) = db_range;
    let (cr_c1, cr_r1, cr_c2, cr_r2) = criteria_range;
    if cr_r2 == cr_r1 {
        return true;
    }
    // Each criteria row (cr_r1+1 .. cr_r2) is one OR-branch
    for cr_row in (cr_r1 + 1)..=cr_r2 {
        let mut row_match = true;
        for cr_col in cr_c1..=cr_c2 {
            let crit = cell_val(cells, cr_row, cr_col);
            if matches!(crit, Variant::Empty) {
                continue;
            } // blank criteria = match all
            // Find the database column this criteria column corresponds to;
            // a criterion under a header naming none matches nothing.
            let header_name = to_str(&cell_val(cells, cr_r1, cr_col));
            // Locate the matching database column
            let db_col = match (db_c1..=db_c2).find(|&c| {
                to_str(&cell_val(cells, db_header_row, c)).eq_ignore_ascii_case(&header_name)
            }) {
                Some(c) => c,
                None => {
                    row_match = false;
                    break;
                }
            };
            let data_val = cell_val(cells, data_row, db_col);
            // A criterion that is the empty string (a formula such as `=""`)
            // matches any text, but not a blank cell.
            let matched = match &crit {
                Variant::Str(text) if text.is_empty() => {
                    matches!(&data_val, Variant::Str(_))
                }
                _ => matches_criteria(&data_val, &crit),
            };
            if !matched {
                row_match = false;
                break;
            }
        }
        if row_match {
            return true;
        }
    }
    false
}

pub(super) fn func_dget(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("DGET requires 3 arguments".into());
    }

    let (db_c1, db_r1, db_c2, db_r2) = require_range(&args[0], "DGET")?;
    let field_val = evaluate(&args[1], cells)?;
    let field_col = resolve_db_field(&field_val, cells, db_c1, db_c2, db_r1)?;
    if field_col > db_c2 {
        return Ok(Variant::Error(ExcelError::Value));
    }

    let (cr_c1, cr_r1, cr_c2, cr_r2) = require_range(&args[2], "DGET")?;

    let db_range = (db_c1, db_r1, db_c2, db_r2);
    let criteria_range = (cr_c1, cr_r1, cr_c2, cr_r2);
    let mut matched: Vec<Variant> = vec![];
    for row in (db_r1 + 1)..=db_r2 {
        if db_row_matches_criteria(cells, row, db_range, criteria_range) {
            let value = cell_val(cells, row, field_col);
            // Records whose field is blank do not count.
            if !matches!(&value, Variant::Empty)
                && !matches!(&value, Variant::Str(s) if s.is_empty())
            {
                matched.push(value);
            }
        }
    }

    match matched.len() {
        0 => Ok(Variant::Error(ExcelError::Value)), // no match
        1 => Ok(matched.remove(0)),
        _ => Ok(Variant::Error(ExcelError::Num)), // multiple matches
    }
}

// ── DSUM / DAVERAGE / DCOUNT / DCOUNTA / DMAX / DMIN ─────────────────────────

/// Pre-compiled criteria for one database function call.
/// `criteria[i]` = one OR-branch; each entry is `(db_col, ParsedCriteria)` (AND within branch).
/// Built once in `db_resolve_args`; matched per data row without header scanning.
pub(super) struct DbCtx {
    pub(super) db_r1: u32,
    pub(super) db_r2: u32,
    pub(super) field_col: u32,
    pub(super) criteria: Vec<Vec<(u32, ParsedCriteria)>>,
}

pub(super) fn db_resolve_args(
    args: &[FormulaExpr],
    cells: &CellMap,
    fname: &str,
) -> Result<Option<DbCtx>, String> {
    if args.len() != 3 {
        return Err(format!("{fname} requires 3 arguments"));
    }
    let (db_c1, db_r1, db_c2, db_r2) = require_range(&args[0], fname)?;
    let field_val = evaluate(&args[1], cells)?;
    let field_col = resolve_db_field(&field_val, cells, db_c1, db_c2, db_r1)?;
    if field_col > db_c2 {
        return Ok(None);
    }
    let (cr_c1, cr_r1, cr_c2, cr_r2) = require_range(&args[2], fname)?;

    // Build header name → db column map once
    let header_map: std::collections::HashMap<String, u32> = (db_c1..=db_c2)
        .map(|c| (to_str(&cell_val(cells, db_r1, c)).to_lowercase(), c))
        .collect();

    // Pre-build criteria: outer = OR rows, inner = (db_col, ParsedCriteria)
    let criteria: Vec<Vec<(u32, ParsedCriteria)>> = if cr_r2 == cr_r1 {
        vec![Vec::new()]
    } else {
        (cr_r1 + 1..=cr_r2)
            .map(|cr_row| {
                let mut branch: Vec<(u32, ParsedCriteria)> = Vec::new();
                let mut valid = true;
                for cr_col in cr_c1..=cr_c2 {
                    let crit_val = cell_val(cells, cr_row, cr_col);
                    if matches!(crit_val, Variant::Empty) {
                        continue;
                    }
                    let header_name = to_str(&cell_val(cells, cr_r1, cr_col)).to_lowercase();
                    if header_name.is_empty() {
                        continue;
                    }
                    match header_map.get(&header_name) {
                        Some(&db_col) => branch.push((db_col, parse_db_criteria(&crit_val))),
                        None => {
                            valid = false;
                            break;
                        }
                    }
                }
                if !valid {
                    vec![(0, ParsedCriteria::CompNum(CompOp::Gt, f64::NAN))]
                } else {
                    branch
                }
            })
            .collect()
    };

    Ok(Some(DbCtx {
        db_r1,
        db_r2,
        field_col,
        criteria,
    }))
}

pub(super) fn db_matched_vals(ctx: &DbCtx, cells: &CellMap) -> Vec<Variant> {
    const EMPTY: Variant = Variant::Empty;
    (ctx.db_r1 + 1..=ctx.db_r2)
        .filter(|&row| {
            ctx.criteria.iter().any(|or_branch| {
                or_branch.iter().all(|(db_col, pcrit)| {
                    matches_parsed(cell_ref(cells, row, *db_col).unwrap_or(&EMPTY), pcrit)
                })
            })
        })
        .map(|row| cell_val(cells, row, ctx.field_col))
        .collect()
}

pub(super) fn func_dsum(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(ctx) = db_resolve_args(args, cells, "DSUM")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let sum: f64 = db_matched_vals(&ctx, cells).iter().filter_map(as_f64).sum();
    Ok(as_integer_if_whole(sum))
}

pub(super) fn func_daverage(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(ctx) = db_resolve_args(args, cells, "DAVERAGE")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let nums: Vec<f64> = db_matched_vals(&ctx, cells)
        .iter()
        .filter_map(as_f64)
        .collect();
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(nums.iter().sum::<f64>() / nums.len() as f64))
}

pub(super) fn func_dcount(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(ctx) = db_resolve_args(args, cells, "DCOUNT")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let count = db_matched_vals(&ctx, cells)
        .iter()
        .filter(|v| as_f64(v).is_some())
        .count();
    Ok(Variant::Integer(count as i64))
}

pub(super) fn func_dcounta(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(ctx) = db_resolve_args(args, cells, "DCOUNTA")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let count = db_matched_vals(&ctx, cells)
        .iter()
        .filter(|v| !matches!(v, Variant::Empty))
        .count();
    Ok(Variant::Integer(count as i64))
}

pub(super) fn func_dmax(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(ctx) = db_resolve_args(args, cells, "DMAX")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let max = db_matched_vals(&ctx, cells)
        .iter()
        .filter_map(as_f64)
        .reduce(f64::max);
    Ok(as_integer_if_whole(max.unwrap_or(0.0)))
}

pub(super) fn func_dmin(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(ctx) = db_resolve_args(args, cells, "DMIN")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    let min = db_matched_vals(&ctx, cells)
        .iter()
        .filter_map(as_f64)
        .reduce(f64::min);
    Ok(as_integer_if_whole(min.unwrap_or(0.0)))
}

pub(super) fn db_numeric_vals(
    args: &[FormulaExpr],
    cells: &CellMap,
    fname: &str,
) -> Result<Option<Vec<f64>>, String> {
    let Some(ctx) = db_resolve_args(args, cells, fname)? else {
        return Ok(None);
    };
    Ok(Some(
        db_matched_vals(&ctx, cells)
            .iter()
            .filter_map(as_f64)
            .collect(),
    ))
}

pub(super) fn func_dproduct(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(nums) = db_numeric_vals(args, cells, "DPRODUCT")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    Ok(as_integer_if_whole(nums.into_iter().product::<f64>()))
}

pub(super) fn func_dstdev(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(nums) = db_numeric_vals(args, cells, "DSTDEV")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    if nums.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let variance =
        nums.iter().map(|value| (value - mean).powi(2)).sum::<f64>() / (nums.len() - 1) as f64;
    Ok(Variant::Float(variance.sqrt()))
}

pub(super) fn func_dstdevp(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(nums) = db_numeric_vals(args, cells, "DSTDEVP")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let variance = nums.iter().map(|value| (value - mean).powi(2)).sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(variance.sqrt()))
}

pub(super) fn func_dvar(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(nums) = db_numeric_vals(args, cells, "DVAR")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    if nums.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(
        nums.iter().map(|value| (value - mean).powi(2)).sum::<f64>() / (nums.len() - 1) as f64,
    ))
}

pub(super) fn func_dvarp(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let Some(nums) = db_numeric_vals(args, cells, "DVARP")? else {
        return Ok(Variant::Error(ExcelError::Ref));
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(
        nums.iter().map(|value| (value - mean).powi(2)).sum::<f64>() / nums.len() as f64,
    ))
}

// ── TOCOL / TOROW ─────────────────────────────────────────────────────────────

/// Flatten any `Variant::Array` items in the collected values so that functions
/// like `WRAPCOLS(SEQUENCE(6), 2)` work correctly even when the first argument
/// returns an Array variant rather than a cell range.
pub(super) fn flatten_array_vals(vals: Vec<Variant>) -> Vec<Variant> {
    // Without nested arrays there is nothing to flatten, and the general path
    // below allocates a one-element vector for every value.
    if !vals.iter().any(|v| matches!(v, Variant::Array(_))) {
        return vals;
    }
    vals.into_iter()
        .flat_map(|v| match v {
            Variant::Array(inner) => inner,
            other => vec![other].into(),
        })
        .collect()
}

pub(super) fn ignore_filter(vals: Vec<Variant>, ignore: u8) -> Vec<Variant> {
    vals.into_iter()
        .filter(|v| {
            let skip_blank = ignore == 1 || ignore == 3;
            let skip_error = ignore == 2 || ignore == 3;
            !(skip_blank && matches!(v, Variant::Empty))
                && !(skip_error && matches!(v, Variant::Error(_)))
        })
        .collect()
}

pub(super) fn func_tocol(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 3 {
        return Err("TOCOL requires 1 to 3 arguments".into());
    }
    let ignore = if args.len() >= 2 {
        let value = to_float(&evaluate(&args[1], cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=3.0).contains(&value) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value as u8
    } else {
        0
    };
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let (rows, cols) = array_shape_for_expr(&args[0], cells, vals.len());
    let scan_by_column = args.len() == 3 && is_truthy(&evaluate(&args[2], cells)?);
    Ok(wrap_array(ignore_filter(
        scan_array_values(vals, rows, cols, scan_by_column),
        ignore,
    )))
}

pub(super) fn func_torow(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 3 {
        return Err("TOROW requires 1 to 3 arguments".into());
    }
    let ignore = if args.len() >= 2 {
        let value = to_float(&evaluate(&args[1], cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=3.0).contains(&value) {
            return Ok(Variant::Error(ExcelError::Value));
        }
        value as u8
    } else {
        0
    };
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let (rows, cols) = array_shape_for_expr(&args[0], cells, vals.len());
    let scan_by_column = args.len() == 3 && is_truthy(&evaluate(&args[2], cells)?);
    Ok(wrap_array(ignore_filter(
        scan_array_values(vals, rows, cols, scan_by_column),
        ignore,
    )))
}

pub(super) fn scan_array_values(
    values: Vec<Variant>,
    rows: usize,
    cols: usize,
    scan_by_column: bool,
) -> Vec<Variant> {
    if !scan_by_column || rows <= 1 || cols <= 1 || rows.checked_mul(cols) != Some(values.len()) {
        return values;
    }
    let mut scanned = Vec::with_capacity(values.len());
    for col in 0..cols {
        for row in 0..rows {
            scanned.push(values[row * cols + col].clone());
        }
    }
    scanned
}

// ── WRAPCOLS / WRAPROWS ───────────────────────────────────────────────────────

pub(super) fn func_wrapcols(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("WRAPCOLS requires 2 arguments".into());
    }
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let wrap_count = to_float(&evaluate(&args[1], cells)?)? as usize;
    if wrap_count == 0 {
        return Err("WRAPCOLS: wrap_count must be > 0".into());
    }
    let pad = if args.len() >= 3 {
        evaluate(&args[2], cells)?
    } else {
        Variant::Empty
    };
    let n_cols = vals.len().div_ceil(wrap_count);
    // Result is row-major of a (wrap_count × n_cols) 2-D table filled column-by-column:
    //   cell (row, col) = vals[col * wrap_count + row]
    if array_too_large(wrap_count, n_cols) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = Vec::with_capacity(wrap_count * n_cols);
    for row in 0..wrap_count {
        for col in 0..n_cols {
            let idx = col * wrap_count + row;
            result.push(if idx < vals.len() {
                vals[idx].clone()
            } else {
                pad.clone()
            });
        }
    }
    Ok(wrap_array(result))
}

pub(super) fn func_wraprows(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("WRAPROWS requires 2 arguments".into());
    }
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let wrap_count = to_float(&evaluate(&args[1], cells)?)? as usize;
    if wrap_count == 0 {
        return Err("WRAPROWS: wrap_count must be > 0".into());
    }
    let pad = if args.len() >= 3 {
        evaluate(&args[2], cells)?
    } else {
        Variant::Empty
    };
    let n_rows = vals.len().div_ceil(wrap_count);
    // Fill row-by-row; pad the last (partial) row if needed.
    if array_too_large(n_rows, wrap_count) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let total = n_rows * wrap_count;
    let mut result = Vec::with_capacity(total);
    for i in 0..total {
        result.push(if i < vals.len() {
            vals[i].clone()
        } else {
            pad.clone()
        });
    }
    Ok(wrap_array(result))
}
