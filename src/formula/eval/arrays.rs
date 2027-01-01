//! Dynamic-array functions.

use super::*;

// ── Array / spill helpers ─────────────────────────────────────────────────────

/// Element-wise boolean comparison op (for array FILTER conditions).
pub(super) fn compare_element(op: &BinOpKind, l: &Variant, r: &Variant) -> bool {
    match op {
        BinOpKind::Eq => operator_eq(l, r),
        BinOpKind::Ne => !operator_eq(l, r),
        BinOpKind::Lt => operator_cmp(l, r) == Ordering::Less,
        BinOpKind::Le => operator_cmp(l, r) != Ordering::Greater,
        BinOpKind::Gt => operator_cmp(l, r) == Ordering::Greater,
        BinOpKind::Ge => operator_cmp(l, r) != Ordering::Less,
        _ => is_truthy(l),
    }
}

/// Evaluate a formula expression to a `Vec<bool>`:
/// - Range → truthy check on each cell
/// - BinOp with a Range lhs → element-wise comparison
/// - Scalar → single-element vec
pub(super) fn eval_as_bool_array(expr: &FormulaExpr, cells: &CellMap) -> Result<Vec<bool>, String> {
    match expr {
        FormulaExpr::Range { .. } => {
            Ok(collect_values(expr, cells)?.iter().map(is_truthy).collect())
        }
        FormulaExpr::BinOp { op, lhs, rhs } => {
            if matches!(op, BinOpKind::Add | BinOpKind::Mul) {
                let lhs_flags = eval_as_bool_array(lhs, cells)?;
                let rhs_flags = eval_as_bool_array(rhs, cells)?;
                if lhs_flags.len() != 1
                    && rhs_flags.len() != 1
                    && lhs_flags.len() != rhs_flags.len()
                {
                    return Err("composite FILTER conditions must have equal length".into());
                }
                let len = lhs_flags.len().max(rhs_flags.len());
                return Ok((0..len)
                    .map(|index| {
                        let left = if lhs_flags.len() == 1 {
                            lhs_flags[0]
                        } else {
                            lhs_flags[index]
                        };
                        let right = if rhs_flags.len() == 1 {
                            rhs_flags[0]
                        } else {
                            rhs_flags[index]
                        };
                        if matches!(op, BinOpKind::Mul) {
                            left && right
                        } else {
                            left || right
                        }
                    })
                    .collect());
            }
            let lhs_vals = flatten_array_vals(collect_values(lhs, cells)?);
            let rhs_vals = flatten_array_vals(collect_values(rhs, cells)?);
            if lhs_vals.len() > 1 || rhs_vals.len() > 1 {
                if lhs_vals.len() != 1 && rhs_vals.len() != 1 && lhs_vals.len() != rhs_vals.len() {
                    return Err("array comparison operands must have equal length".into());
                }
                let len = lhs_vals.len().max(rhs_vals.len());
                Ok((0..len)
                    .map(|index| {
                        let left = if lhs_vals.len() == 1 {
                            &lhs_vals[0]
                        } else {
                            &lhs_vals[index]
                        };
                        let right = if rhs_vals.len() == 1 {
                            &rhs_vals[0]
                        } else {
                            &rhs_vals[index]
                        };
                        compare_element(op, left, right)
                    })
                    .collect())
            } else {
                Ok(vec![is_truthy(&evaluate(expr, cells)?)])
            }
        }
        _ => match evaluate(expr, cells)? {
            Variant::Array(values) => Ok(values.iter().map(is_truthy).collect()),
            value => Ok(vec![is_truthy(&value)]),
        },
    }
}

pub(super) fn wrap_array(mut vals: Vec<Variant>) -> Variant {
    match vals.len() {
        0 => Variant::Empty,
        1 => vals.remove(0),
        _ => Variant::Array(vals.into()),
    }
}

// ── FILTER ────────────────────────────────────────────────────────────────────

#[derive(Default)]
pub(super) struct FilterXmlNode {
    pub(super) name: String,
    pub(super) text: String,
    pub(super) attrs: HashMap<String, String>,
}

pub(super) fn filterxml_name_and_attrs(raw: &str) -> Option<(String, HashMap<String, String>)> {
    let mut parts = raw.split_whitespace();
    let name = parts.next()?.trim().to_string();
    if name.is_empty() {
        return None;
    }
    let mut attrs = HashMap::new();
    for part in parts {
        let (key, value) = part.split_once('=')?;
        let value = value.trim_matches(['"', '\'']);
        attrs.insert(key.to_string(), value.to_string());
    }
    Some((name, attrs))
}

pub(super) fn filterxml_xpath_match(path: &[String], query: &[&str], descendant: bool) -> bool {
    if path.len() < query.len() {
        return false;
    }
    let offset = if descendant {
        path.len() - query.len()
    } else {
        0
    };
    (!descendant && path.len() != query.len())
        || path[offset..]
            .iter()
            .zip(query)
            .all(|(name, expected)| *expected == "*" || name == expected)
}

pub(super) fn func_filterxml(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("FILTERXML requires 2 arguments".into());
    }
    let xml = to_str(&evaluate(&args[0], cells)?);
    let xpath = to_str(&evaluate(&args[1], cells)?);
    let descendant = xpath.starts_with("//");
    let normalized = xpath.trim_start_matches('/');
    let mut query_parts = normalized
        .split('/')
        .filter(|part| !part.is_empty())
        .collect::<Vec<_>>();
    if query_parts.is_empty() || (!descendant && !xpath.starts_with('/')) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let attribute = query_parts
        .last()
        .and_then(|part| part.strip_prefix('@'))
        .map(str::to_string);
    if attribute.is_some() {
        query_parts.pop();
    }
    if query_parts.last() == Some(&"text()") {
        query_parts.pop();
    }
    if query_parts.is_empty() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let mut stack: Vec<FilterXmlNode> = Vec::new();
    let mut path: Vec<String> = Vec::new();
    let mut values = Vec::new();
    let mut cursor = 0;
    while cursor < xml.len() {
        let Some(relative_open) = xml[cursor..].find('<') else {
            if let Some(node) = stack.last_mut() {
                node.text.push_str(&xml[cursor..]);
            }
            break;
        };
        if relative_open > 0
            && let Some(node) = stack.last_mut()
        {
            node.text.push_str(&xml[cursor..cursor + relative_open]);
        }
        let open = cursor + relative_open;
        let Some(relative_end) = xml[open..].find('>') else {
            return Ok(Variant::Error(ExcelError::Value));
        };
        let end = open + relative_end;
        let token = xml[open + 1..end].trim();
        if token.starts_with('?') || token.starts_with('!') {
            cursor = end + 1;
            continue;
        }
        if let Some(close_name) = token.strip_prefix('/') {
            let Some(node) = stack.pop() else {
                return Ok(Variant::Error(ExcelError::Value));
            };
            if node.name != close_name.trim() {
                return Ok(Variant::Error(ExcelError::Value));
            }
            if filterxml_xpath_match(&path, &query_parts, descendant) {
                let value = attribute
                    .as_ref()
                    .and_then(|name| node.attrs.get(name).cloned())
                    .unwrap_or_else(|| node.text.trim().to_string());
                values.push(Variant::Str(value.into()));
            }
            path.pop();
        } else {
            let self_closing = token.ends_with('/');
            let start = token.trim_end_matches('/').trim();
            let Some((name, attrs)) = filterxml_name_and_attrs(start) else {
                return Ok(Variant::Error(ExcelError::Value));
            };
            path.push(name.clone());
            stack.push(FilterXmlNode {
                name,
                text: String::new(),
                attrs,
            });
            if self_closing {
                let node = stack.pop().expect("just pushed");
                if filterxml_xpath_match(&path, &query_parts, descendant) {
                    let value = attribute
                        .as_ref()
                        .and_then(|name| node.attrs.get(name).cloned())
                        .unwrap_or_default();
                    values.push(Variant::Str(value.into()));
                }
                path.pop();
            }
        }
        cursor = end + 1;
    }
    if !stack.is_empty() {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if values.is_empty() {
        Ok(Variant::Error(ExcelError::NA))
    } else {
        Ok(wrap_array(values))
    }
}

pub(super) fn groupby_aggregate(name: &str, values: &[Variant]) -> Result<Variant, String> {
    let nums: Vec<f64> = values.iter().filter_map(as_f64).collect();
    match name.to_ascii_uppercase().as_str() {
        "SUM" => Ok(as_integer_if_whole(nums.iter().sum())),
        "AVERAGE" => {
            if nums.is_empty() {
                return Ok(Variant::Error(ExcelError::DivZero));
            }
            Ok(Variant::Float(nums.iter().sum::<f64>() / nums.len() as f64))
        }
        "COUNT" => Ok(Variant::Integer(nums.len() as i64)),
        "COUNTA" => Ok(Variant::Integer(
            values
                .iter()
                .filter(|value| !matches!(value, Variant::Empty))
                .count() as i64,
        )),
        "MAX" => nums
            .iter()
            .copied()
            .reduce(f64::max)
            .map(as_integer_if_whole)
            .ok_or_else(|| "GROUPBY: MAX has no numeric values".into()),
        "MIN" => nums
            .iter()
            .copied()
            .reduce(f64::min)
            .map(as_integer_if_whole)
            .ok_or_else(|| "GROUPBY: MIN has no numeric values".into()),
        "PRODUCT" => Ok(as_integer_if_whole(nums.iter().product())),
        _ => Err(format!("GROUPBY: unsupported aggregate {}", name)),
    }
}

pub(super) fn groupby_reduce(
    reducer: &FormulaExpr,
    values: &[Variant],
    cells: &CellMap,
) -> Result<Variant, String> {
    groupby_reduce_with_total(reducer, values, values, cells)
}

pub(super) fn groupby_reduce_with_total(
    reducer: &FormulaExpr,
    values: &[Variant],
    total: &[Variant],
    cells: &CellMap,
) -> Result<Variant, String> {
    if matches!(reducer, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("LAMBDA"))
    {
        let (params, _) = extract_lambda(reducer)?;
        let args = if params.len() >= 2 {
            vec![
                Variant::Array(values.to_vec().into()),
                Variant::Array(total.to_vec().into()),
            ]
        } else {
            vec![Variant::Array(values.to_vec().into())]
        };
        return call_lambda(reducer, args, cells);
    }
    let name = match reducer {
        FormulaExpr::FuncCall {
            name,
            args: call_args,
        } if call_args.is_empty() => name,
        FormulaExpr::Str(name) => name,
        _ => return Ok(Variant::Error(ExcelError::Value)),
    };
    groupby_aggregate(name, values)
}

pub(super) fn func_groupby(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 8 {
        return Err("GROUPBY requires 3 to 8 arguments".into());
    }
    let mut group_values = flatten_array_vals(collect_values(&args[0], cells)?);
    let mut data_values = flatten_array_vals(collect_values(&args[1], cells)?);
    let (mut group_rows, group_cols) = array_shape_for_expr(&args[0], cells, group_values.len());
    let (data_rows, data_cols) = array_shape_for_expr(&args[1], cells, data_values.len());
    if group_cols == 0 || data_cols == 0 || group_rows != data_rows {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let reducer = &args[2];
    let reducer_vertical = matches!(
        reducer,
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("VSTACK") && !args.is_empty()
    );
    let reducers: Vec<&FormulaExpr> = match reducer {
        FormulaExpr::FuncCall { name, args }
            if (name.eq_ignore_ascii_case("HSTACK") || name.eq_ignore_ascii_case("VSTACK")) =>
        {
            if args.is_empty() {
                return Ok(Variant::Error(ExcelError::Value));
            }
            args.iter().collect()
        }
        _ => vec![reducer],
    };
    if reducers.iter().any(|reducer| {
        !matches!(reducer, FormulaExpr::Str(_))
            && !matches!(reducer, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("LAMBDA"))
            && !matches!(reducer, FormulaExpr::FuncCall { args, .. } if args.is_empty())
    }) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let reducer_count = reducers.len();
    let output_value_count = if reducer_vertical {
        data_cols
    } else {
        data_cols.saturating_mul(reducer_count)
    };
    let integer_option = |index: usize, default: i64| -> Result<i64, String> {
        let Some(expr) = args
            .get(index)
            .filter(|e| !matches!(e, FormulaExpr::Omitted))
        else {
            return Ok(default);
        };
        match evaluate(expr, cells)? {
            Variant::Integer(value) => Ok(value),
            Variant::Float(value) if value.is_finite() && value.fract() == 0.0 => Ok(value as i64),
            _ => Ok(i64::MIN),
        }
    };
    let field_headers = integer_option(3, 0)?;
    if !(0..=3).contains(&field_headers) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    // Excel shows a grand total row unless total_depth says otherwise
    let total_depth = integer_option(4, 1)?;
    if !(-2..=2).contains(&total_depth) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let generated_headers = field_headers == 2;
    let input_headers = field_headers == 1 || field_headers == 3;
    let header_values = if input_headers {
        if group_rows < 2 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let mut headers = group_values[..group_cols].to_vec();
        if reducer_vertical {
            headers.extend(data_values[..data_cols].iter().cloned());
        } else {
            for _ in &reducers {
                headers.extend(data_values[..data_cols].iter().cloned());
            }
        }
        Some(headers)
    } else if generated_headers {
        let mut headers = (1..=group_cols)
            .map(|index| Variant::Str(format!("Field{index}").into()))
            .collect::<Vec<_>>();
        if reducer_vertical {
            headers.extend((1..=data_cols).map(|index| {
                if data_cols == 1 {
                    Variant::Str("Values".into())
                } else {
                    Variant::Str(format!("Value{index}").into())
                }
            }));
        } else {
            for reducer_index in 0..reducer_count {
                headers.extend((1..=data_cols).map(|index| {
                    if data_cols == 1 && reducer_count == 1 {
                        Variant::Str("Values".into())
                    } else {
                        Variant::Str(format!("Value{}-{}", reducer_index + 1, index).into())
                    }
                }));
            }
        }
        Some(headers)
    } else {
        None
    };
    if input_headers {
        group_values.drain(..group_cols);
        data_values.drain(..data_cols);
        group_rows -= 1;
    }
    let present = |index: usize| {
        args.get(index)
            .filter(|expr| !matches!(expr, FormulaExpr::Omitted))
    };
    let filter = if let Some(filter_expr) = present(6) {
        let flags = eval_as_bool_array(filter_expr, cells)?;
        if flags.len() != group_rows {
            return Ok(Variant::Error(ExcelError::Value));
        }
        Some(flags)
    } else {
        None
    };
    let mut groups: Vec<(Vec<Variant>, Vec<Vec<Variant>>)> = Vec::new();
    let mut included_values = vec![Vec::new(); data_cols];
    for index in 0..group_rows {
        check_formula_deadline()?;
        if filter.as_ref().is_some_and(|flags| !flags[index]) {
            continue;
        }
        let key = group_values[index * group_cols..(index + 1) * group_cols].to_vec();
        let row_values = data_values[index * data_cols..(index + 1) * data_cols].to_vec();
        for (column, value) in row_values.iter().enumerate() {
            included_values[column].push(value.clone());
        }
        if let Some((_, group_data)) = groups.iter_mut().find(|(candidate, _)| {
            candidate.len() == key.len()
                && candidate
                    .iter()
                    .zip(&key)
                    .all(|(left, right)| variant_eq(left, right))
        }) {
            group_data.push(row_values);
        } else {
            groups.push((key, vec![row_values]));
        }
    }
    let sort_orders = if let Some(sort_expr) = present(5) {
        let value = evaluate(sort_expr, cells)?;
        let scalar_order = |value: &Variant| match value {
            Variant::Integer(value) if *value == 1 || *value == -1 => Some(*value),
            Variant::Float(value) if *value == 1.0 || *value == -1.0 => Some(*value as i64),
            _ => None,
        };
        match value {
            Variant::Array(values) => {
                if values.len() != group_cols {
                    return Ok(Variant::Error(ExcelError::Value));
                }
                let Some(orders) = values.iter().map(scalar_order).collect::<Option<Vec<_>>>()
                else {
                    return Ok(Variant::Error(ExcelError::Value));
                };
                orders
            }
            value => {
                let Some(order) = scalar_order(&value) else {
                    return Ok(Variant::Error(ExcelError::Value));
                };
                vec![order; group_cols]
            }
        }
    } else {
        vec![1; group_cols]
    };
    // Excel sorts the groups ascending unless told otherwise.
    {
        groups.sort_by(|left, right| {
            left.0
                .iter()
                .zip(&right.0)
                .zip(&sort_orders)
                .map(|((left, right), order)| {
                    let ordering = variant_cmp(left, right)
                        .unwrap_or_else(|_| to_str(left).cmp(&to_str(right)));
                    if *order < 0 {
                        ordering.reverse()
                    } else {
                        ordering
                    }
                })
                .find(|ordering| *ordering != Ordering::Equal)
                .unwrap_or(Ordering::Equal)
        });
    }
    let width = group_cols + output_value_count;
    let reduce_rows =
        |reducer: &FormulaExpr, rows: &[Vec<Variant>]| -> Result<Vec<Variant>, String> {
            (0..data_cols)
                .map(|column| {
                    let values = rows
                        .iter()
                        .map(|row| row[column].clone())
                        .collect::<Vec<_>>();
                    groupby_reduce_with_total(reducer, &values, &included_values[column], cells)
                })
                .collect()
        };
    let totals = if total_depth != 0 {
        Some(
            reducers
                .iter()
                .map(|reducer| {
                    included_values
                        .iter()
                        .map(|values| groupby_reduce_with_total(reducer, values, values, cells))
                        .collect::<Result<Vec<_>, _>>()
                })
                .collect::<Result<Vec<_>, _>>()?
                .into_iter()
                .flatten()
                .collect::<Vec<_>>(),
        )
    } else {
        None
    };
    let mut result = Vec::with_capacity(
        header_values.as_ref().map_or(0, Vec::len)
            + (groups.len() + usize::from(totals.is_some())) * width,
    );
    if let Some(headers) = header_values {
        result.extend(headers);
    }
    if total_depth < 0 {
        result.push(Variant::Str("Total".into()));
        result.extend((1..group_cols).map(|_| Variant::Empty));
        result.extend(totals.clone().expect("total requested"));
    }
    for index in 0..groups.len() {
        check_formula_deadline()?;
        let (key, group_data) = &groups[index];
        if total_depth == -2 && group_cols >= 2 {
            let prefix = &key[..group_cols.saturating_sub(1)];
            let parent_appeared_before = groups[..index]
                .iter()
                .any(|(candidate_key, _)| candidate_key[..group_cols.saturating_sub(1)] == *prefix);
            if !parent_appeared_before {
                let mut subtotal_rows = Vec::new();
                for (candidate_key, candidate_data) in &groups {
                    if candidate_key[..group_cols.saturating_sub(1)] == *prefix {
                        subtotal_rows.extend(candidate_data.iter().cloned());
                    }
                }
                result.extend(prefix.iter().cloned());
                result.push(Variant::Str("Subtotal".into()));
                for reducer in &reducers {
                    result.extend(reduce_rows(reducer, &subtotal_rows)?);
                }
            }
        }
        result.extend(key.clone());
        for reducer in &reducers {
            result.extend(reduce_rows(reducer, group_data)?);
        }
        if total_depth == 2 && group_cols >= 2 {
            let prefix = &key[..group_cols.saturating_sub(1)];
            let parent_appears_later = groups[index + 1..]
                .iter()
                .any(|(candidate_key, _)| candidate_key[..group_cols.saturating_sub(1)] == *prefix);
            if !parent_appears_later {
                let mut subtotal_rows = Vec::new();
                for (candidate_key, candidate_data) in &groups {
                    if candidate_key[..group_cols.saturating_sub(1)] == *prefix {
                        subtotal_rows.extend(candidate_data.iter().cloned());
                    }
                }
                result.extend(prefix.iter().cloned());
                result.push(Variant::Str("Subtotal".into()));
                for reducer in &reducers {
                    result.extend(reduce_rows(reducer, &subtotal_rows)?);
                }
            }
        }
    }
    if total_depth > 0 {
        result.push(Variant::Str("Total".into()));
        result.extend((1..group_cols).map(|_| Variant::Empty));
        result.extend(totals.expect("total requested"));
    }
    Ok(wrap_array(result))
}

pub(super) fn func_pivotby(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(4..=11).contains(&args.len()) {
        return Err("PIVOTBY requires 4 to 11 arguments".into());
    }
    let mut row_values = flatten_array_vals(collect_values(&args[0], cells)?);
    let mut col_values = flatten_array_vals(collect_values(&args[1], cells)?);
    let mut data_values = flatten_array_vals(collect_values(&args[2], cells)?);
    let (mut row_rows, row_cols) = array_shape_for_expr(&args[0], cells, row_values.len());
    let (col_rows, col_cols) = array_shape_for_expr(&args[1], cells, col_values.len());
    let (data_rows, data_cols) = array_shape_for_expr(&args[2], cells, data_values.len());
    if row_cols == 0
        || col_cols == 0
        || data_cols == 0
        || row_rows != col_rows
        || row_rows != data_rows
        || data_values.len() != data_rows * data_cols
    {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let field_headers_arg = args.get(4).filter(|e| !matches!(e, FormulaExpr::Omitted));
    let explicit_field_headers = field_headers_arg.is_some();
    let field_headers = match field_headers_arg
        .map(|expr| evaluate(expr, cells))
        .transpose()?
    {
        None => 3,
        Some(Variant::Integer(value)) => value,
        Some(Variant::Float(value)) if value.is_finite() && value.fract() == 0.0 => value as i64,
        Some(_) => i64::MIN,
    };
    if !(0..=3).contains(&field_headers) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let automatic_input_headers = !explicit_field_headers
        && data_rows >= 2
        && matches!(data_values.first(), Some(Variant::Str(_)))
        && matches!(
            data_values.get(data_cols),
            Some(Variant::Integer(_) | Variant::Float(_))
        );
    let input_headers = if explicit_field_headers {
        matches!(field_headers, 1 | 3)
    } else {
        automatic_input_headers
    };
    if input_headers {
        if row_rows < 2 || col_rows < 2 || data_rows < 2 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        row_values.drain(..row_cols);
        col_values.drain(..col_cols);
        data_values.drain(..data_cols);
        row_rows -= 1;
    }
    // Automatic (omitted) keeps the historical layout; explicit 0/1 omit
    // the generated header row, while 2/3 retain it.
    let show_field_header_row = if explicit_field_headers {
        matches!(field_headers, 2 | 3)
    } else if automatic_input_headers {
        row_cols > 1 || col_cols > 1
    } else {
        true
    };
    if let Some(filter_expr) = args.get(9) {
        let flags = eval_as_bool_array(filter_expr, cells)?;
        if flags.len() != row_rows {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let selected = flags
            .into_iter()
            .enumerate()
            .filter_map(|(index, keep)| keep.then_some(index))
            .collect::<Vec<_>>();
        row_values = selected
            .iter()
            .flat_map(|&index| {
                row_values[index * row_cols..(index + 1) * row_cols]
                    .iter()
                    .cloned()
            })
            .collect();
        col_values = selected
            .iter()
            .flat_map(|&index| {
                col_values[index * col_cols..(index + 1) * col_cols]
                    .iter()
                    .cloned()
            })
            .collect();
        data_values = selected
            .iter()
            .flat_map(|&index| {
                data_values[index * data_cols..(index + 1) * data_cols]
                    .iter()
                    .cloned()
            })
            .collect();
    }
    let data_rows = row_values.len() / row_cols;
    let reducer = &args[3];
    let reducer_vertical = matches!(
        reducer,
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("VSTACK") && !args.is_empty()
    );
    let reducers: Vec<&FormulaExpr> = match reducer {
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("HSTACK") || name.eq_ignore_ascii_case("VSTACK") =>
        {
            if args.is_empty() {
                return Ok(Variant::Error(ExcelError::Value));
            }
            args.iter().collect()
        }
        _ => vec![reducer],
    };
    if reducers.iter().any(|reducer| {
        !matches!(reducer, FormulaExpr::Str(_))
            && !matches!(reducer, FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("LAMBDA"))
            && !matches!(reducer, FormulaExpr::FuncCall { args, .. } if args.is_empty())
    }) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let reducer_count = reducers.len();
    let output_value_count = if reducer_vertical {
        data_cols
    } else {
        data_cols.saturating_mul(reducer_count)
    };
    // Excel shows grand totals unless row/col_total_depth says otherwise
    let total_depth = |index: usize| -> Result<i64, String> {
        let Some(expr) = args
            .get(index)
            .filter(|e| !matches!(e, FormulaExpr::Omitted))
        else {
            return Ok(1);
        };
        match evaluate(expr, cells)? {
            Variant::Integer(value) => Ok(value),
            Variant::Float(value) if value.is_finite() && value.fract() == 0.0 => Ok(value as i64),
            _ => Ok(i64::MIN),
        }
    };
    let row_total_depth = total_depth(5)?;
    let col_total_depth = total_depth(7)?;
    if !(-2..=2).contains(&row_total_depth) || !(-2..=2).contains(&col_total_depth) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if row_total_depth.unsigned_abs() >= 2 && row_cols < 2 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if col_total_depth.unsigned_abs() >= 2 && col_cols < 2 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let relative_to = match args.get(10) {
        None | Some(FormulaExpr::Omitted) => 0,
        Some(expr) => match evaluate(expr, cells)? {
            Variant::Integer(value) => value,
            Variant::Float(value) if value.is_finite() && value.fract() == 0.0 => value as i64,
            _ => i64::MIN,
        },
    };
    if !(0..=4).contains(&relative_to) {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let mut row_keys: Vec<Vec<Variant>> = Vec::new();
    let mut col_keys: Vec<Vec<Variant>> = Vec::new();
    let key_equal = |left: &[Variant], right: &[Variant]| {
        left.len() == right.len()
            && left
                .iter()
                .zip(right)
                .all(|(left, right)| variant_eq(left, right))
    };
    for row in 0..data_rows {
        check_formula_deadline()?;
        let key = row_values[row * row_cols..(row + 1) * row_cols].to_vec();
        if !row_keys.iter().any(|candidate| key_equal(candidate, &key)) {
            row_keys.push(key);
        }
        let key = col_values[row * col_cols..(row + 1) * col_cols].to_vec();
        if !col_keys.iter().any(|candidate| key_equal(candidate, &key)) {
            col_keys.push(key);
        }
    }
    let sort_order = |index: usize| -> Result<Option<Vec<i64>>, String> {
        let Some(expr) = args
            .get(index)
            .filter(|e| !matches!(e, FormulaExpr::Omitted))
        else {
            return Ok(None);
        };
        let parse = |value: Variant| -> i64 {
            match value {
                Variant::Integer(value) => value,
                Variant::Float(value) if value.is_finite() && value.fract() == 0.0 => value as i64,
                _ => i64::MIN,
            }
        };
        Ok(Some(match evaluate(expr, cells)? {
            Variant::Array(values) => values.into_iter().map(parse).collect(),
            value => vec![parse(value)],
        }))
    };
    let row_sort_order = sort_order(6)?;
    let col_sort_order = sort_order(8)?;
    let valid_sort_order = |orders: &Option<Vec<i64>>, width: usize| {
        orders.as_ref().is_none_or(|orders| {
            !orders.is_empty()
                && orders.iter().all(|order| {
                    *order != 0
                        && if orders.len() == 1 {
                            order.unsigned_abs() as usize <= width + data_cols
                        } else {
                            order.unsigned_abs() as usize <= width
                        }
                })
        })
    };
    if !valid_sort_order(&row_sort_order, row_cols) || !valid_sort_order(&col_sort_order, col_cols)
    {
        return Ok(Variant::Error(ExcelError::Value));
    }
    // Excel sorts row and column fields ascending unless told otherwise.
    let row_sort_order = row_sort_order.or_else(|| Some((1..=row_cols as i64).collect()));
    let col_sort_order = col_sort_order.or_else(|| Some((1..=col_cols as i64).collect()));
    let sort_aggregate =
        |row_key: Option<&[Variant]>, col_key: Option<&[Variant]>, data_col: usize| {
            let group = row_values
                .chunks(row_cols)
                .zip(col_values.chunks(col_cols))
                .enumerate()
                .filter(|(index, (row, col))| {
                    row_key.is_none_or(|key| key_equal(key, row))
                        && col_key.is_none_or(|key| key_equal(key, col))
                        && *index < data_rows
                })
                .map(|(index, _)| data_values[index * data_cols + data_col].clone())
                .collect::<Vec<_>>();
            groupby_reduce(reducer, &group, cells).unwrap_or(Variant::Empty)
        };
    let sort_key_values = |keys: &[Vec<Variant>], axis_width: usize, rows_axis: bool| {
        keys.iter()
            .map(|key| {
                (0..data_cols)
                    .map(|data_col| {
                        if rows_axis {
                            sort_aggregate(Some(key), None, data_col)
                        } else {
                            sort_aggregate(None, Some(key), data_col)
                        }
                    })
                    .collect::<Vec<_>>()
            })
            .map(|values| (axis_width, values))
            .collect::<Vec<_>>()
    };
    let compare_keys = |left: (&[Variant], &[Variant]),
                        right: (&[Variant], &[Variant]),
                        orders: &[i64],
                        width: usize| {
        orders
            .iter()
            .map(|order| {
                let index = order.unsigned_abs() as usize - 1;
                let (left_value, right_value) = if index < width {
                    (&left.0[index], &right.0[index])
                } else {
                    (&left.1[index - width], &right.1[index - width])
                };
                let comparison = variant_cmp(left_value, right_value)
                    .unwrap_or_else(|_| to_str(left_value).cmp(&to_str(right_value)));
                if *order < 0 {
                    comparison.reverse()
                } else {
                    comparison
                }
            })
            .find(|ordering| *ordering != Ordering::Equal)
            .unwrap_or(Ordering::Equal)
    };
    if let Some(orders) = row_sort_order {
        let values = sort_key_values(&row_keys, row_cols, true);
        let mut paired = row_keys.into_iter().zip(values).collect::<Vec<_>>();
        paired.sort_by(|left, right| {
            compare_keys(
                (&left.0, &left.1.1),
                (&right.0, &right.1.1),
                &orders,
                row_cols,
            )
        });
        row_keys = paired.into_iter().map(|(key, _)| key).collect();
    }
    if let Some(orders) = col_sort_order {
        let values = sort_key_values(&col_keys, col_cols, false);
        let mut paired = col_keys.into_iter().zip(values).collect::<Vec<_>>();
        paired.sort_by(|left, right| {
            compare_keys(
                (&left.0, &left.1.1),
                (&right.0, &right.1.1),
                &orders,
                col_cols,
            )
        });
        col_keys = paired.into_iter().map(|(key, _)| key).collect();
    }
    let mut col_segments: Vec<(Vec<Variant>, bool)> = Vec::new();
    for (index, col_key) in col_keys.iter().enumerate() {
        check_formula_deadline()?;
        let parent = &col_key[..col_cols.saturating_sub(1)];
        let first_in_parent =
            index == 0 || col_keys[index - 1][..col_cols.saturating_sub(1)] != *parent;
        let last_in_parent = index + 1 == col_keys.len()
            || col_keys[index + 1][..col_cols.saturating_sub(1)] != *parent;
        if col_total_depth == -2 && first_in_parent {
            col_segments.push((parent.to_vec(), true));
        }
        col_segments.push((col_key.clone(), false));
        if col_total_depth == 2 && last_in_parent {
            col_segments.push((parent.to_vec(), true));
        }
    }
    let total_column = row_total_depth != 0 || col_total_depth != 0;
    let row_total_cols = usize::from(total_column) * output_value_count;
    let output_cols = row_cols + col_segments.len() * output_value_count + row_total_cols;
    let row_subtotal_count = if row_total_depth.unsigned_abs() >= 2 {
        row_keys
            .windows(2)
            .filter(|keys| keys[0][..row_cols - 1] != keys[1][..row_cols - 1])
            .count()
            + usize::from(!row_keys.is_empty())
    } else {
        0
    };
    let output_rows = row_keys.len() + row_subtotal_count + 1 + usize::from(col_total_depth != 0);
    if array_too_large(output_rows, output_cols) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = Vec::with_capacity(output_rows * output_cols);
    if show_field_header_row {
        if col_total_depth < 0 {
            result.push(Variant::Str("Total".into()));
            result.extend(std::iter::repeat_n(Variant::Empty, row_cols - 1));
        } else {
            result.extend(std::iter::repeat_n(Variant::Empty, row_cols));
        }
    } else if col_total_depth < 0 {
        result.extend(std::iter::repeat_n(Variant::Empty, row_cols));
    }
    let collect_matching = |row_key: Option<&[Variant]>,
                            row_prefix: bool,
                            col_key: Option<&[Variant]>,
                            col_prefix: bool,
                            data_col: usize| {
        row_values
            .chunks(row_cols)
            .zip(col_values.chunks(col_cols))
            .enumerate()
            .filter(|(index, (row, col))| {
                let row_matches = row_key.is_none_or(|key| {
                    if row_prefix {
                        row.starts_with(key)
                    } else {
                        key_equal(key, row)
                    }
                });
                let col_matches = col_key.is_none_or(|key| {
                    if col_prefix {
                        col.starts_with(key)
                    } else {
                        key_equal(key, col)
                    }
                });
                row_matches && col_matches && *index < data_rows
            })
            .map(|(index, _)| data_values[index * data_cols + data_col].clone())
            .collect::<Vec<_>>()
    };
    let reduce_values = |reducer: &FormulaExpr, subset: &[Variant], total: &[Variant]| {
        check_formula_deadline()?;
        if matches!(
            reducer,
            FormulaExpr::FuncCall { name, .. } if name.eq_ignore_ascii_case("LAMBDA")
        ) {
            let (params, _) = extract_lambda(reducer)?;
            let args = if params.len() >= 2 {
                vec![
                    Variant::Array(subset.to_vec().into()),
                    Variant::Array(total.to_vec().into()),
                ]
            } else {
                vec![Variant::Array(subset.to_vec().into())]
            };
            return call_lambda(reducer, args, cells);
        }
        let is_percentof = matches!(
            reducer,
            FormulaExpr::FuncCall { name, args }
                if name.eq_ignore_ascii_case("PERCENTOF") && args.is_empty()
        );
        if !is_percentof {
            return groupby_reduce(reducer, subset, cells);
        }
        let sum = |values: &[Variant]| values.iter().filter_map(as_f64).sum::<f64>();
        let numerator = sum(subset);
        let denominator = sum(total);
        if !numerator.is_finite() || !denominator.is_finite() {
            return Ok(Variant::Error(ExcelError::Num));
        }
        if denominator == 0.0 {
            return Ok(Variant::Error(ExcelError::DivZero));
        }
        Ok(as_integer_if_whole(numerator / denominator))
    };
    let reduce_matching = |reducer: &FormulaExpr,
                           row_key: Option<&[Variant]>,
                           row_prefix: bool,
                           col_key: Option<&[Variant]>,
                           col_prefix: bool,
                           data_col: usize| {
        let subset = collect_matching(row_key, row_prefix, col_key, col_prefix, data_col);
        let total = match relative_to {
            0 => collect_matching(None, false, col_key, col_prefix, data_col),
            1 => collect_matching(row_key, row_prefix, None, false, data_col),
            2 => collect_matching(None, false, None, false, data_col),
            3 => {
                let parent = col_key.map(|key| &key[..key.len().saturating_sub(1)]);
                collect_matching(None, false, parent, true, data_col)
            }
            4 => {
                let parent = row_key.map(|key| &key[..key.len().saturating_sub(1)]);
                collect_matching(parent, true, None, false, data_col)
            }
            _ => unreachable!(),
        };
        reduce_values(reducer, &subset, &total)
    };
    let aggregate = |reducer: &FormulaExpr,
                     row_key: Option<&[Variant]>,
                     col_key: Option<&[Variant]>,
                     data_col: usize| {
        reduce_matching(reducer, row_key, false, col_key, false, data_col)
    };
    let aggregate_row_prefix = |reducer: &FormulaExpr,
                                prefix: &[Variant],
                                col_key: Option<&[Variant]>,
                                data_col: usize| {
        reduce_matching(reducer, Some(prefix), true, col_key, false, data_col)
    };
    let aggregate_col_prefix = |reducer: &FormulaExpr,
                                row_key: Option<&[Variant]>,
                                prefix: &[Variant],
                                data_col: usize| {
        reduce_matching(reducer, row_key, false, Some(prefix), true, data_col)
    };
    let aggregate_segment = |reducer: &FormulaExpr,
                             row_key: Option<&[Variant]>,
                             segment: &(Vec<Variant>, bool),
                             data_col: usize| {
        if segment.1 {
            aggregate_col_prefix(reducer, row_key, &segment.0, data_col)
        } else {
            aggregate(reducer, row_key, Some(segment.0.as_slice()), data_col)
        }
    };
    let aggregate_row_segment = |reducer: &FormulaExpr,
                                 prefix: &[Variant],
                                 segment: &(Vec<Variant>, bool),
                                 data_col: usize| {
        reduce_matching(
            reducer,
            Some(prefix),
            true,
            Some(segment.0.as_slice()),
            segment.1,
            data_col,
        )
    };
    if show_field_header_row {
        for (col_key, subtotal) in &col_segments {
            let label = if *subtotal {
                Variant::Str("Subtotal".into())
            } else {
                col_key.last().cloned().unwrap_or(Variant::Empty)
            };
            if reducer_vertical {
                result.extend(std::iter::repeat_n(label, data_cols));
            } else {
                for _ in &reducers {
                    result.extend(std::iter::repeat_n(label.clone(), data_cols));
                }
            }
        }
        if total_column {
            result.extend(std::iter::repeat_n(
                Variant::Str("Total".into()),
                output_value_count,
            ));
        }
    }
    if col_total_depth < 0 {
        if reducer_vertical {
            for reducer in &reducers {
                result.extend(std::iter::repeat_n(Variant::Empty, row_cols));
                for segment in &col_segments {
                    for data_col in 0..data_cols {
                        result.push(aggregate_segment(reducer, None, segment, data_col)?);
                    }
                }
                for data_col in 0..data_cols {
                    result.push(aggregate(reducer, None, None, data_col)?);
                }
            }
        } else {
            for segment in &col_segments {
                for reducer in &reducers {
                    for data_col in 0..data_cols {
                        result.push(aggregate_segment(reducer, None, segment, data_col)?);
                    }
                }
            }
            for reducer in &reducers {
                for data_col in 0..data_cols {
                    result.push(aggregate(reducer, None, None, data_col)?);
                }
            }
        }
    }
    let emit_subtotal = |result: &mut Vec<Variant>, prefix: &[Variant]| -> Result<(), String> {
        result.extend(prefix.iter().cloned());
        result.push(Variant::Str("Subtotal".into()));
        if reducer_vertical {
            for reducer in &reducers {
                for segment in &col_segments {
                    for data_col in 0..data_cols {
                        result.push(aggregate_row_segment(reducer, prefix, segment, data_col)?);
                    }
                }
                if row_total_depth != 0 {
                    for data_col in 0..data_cols {
                        result.push(aggregate_row_prefix(reducer, prefix, None, data_col)?);
                    }
                } else if total_column {
                    result.extend(std::iter::repeat_n(Variant::Empty, output_value_count));
                }
            }
        } else {
            for segment in &col_segments {
                for reducer in &reducers {
                    for data_col in 0..data_cols {
                        result.push(aggregate_row_segment(reducer, prefix, segment, data_col)?);
                    }
                }
            }
            if row_total_depth != 0 {
                for reducer in &reducers {
                    for data_col in 0..data_cols {
                        result.push(aggregate_row_prefix(reducer, prefix, None, data_col)?);
                    }
                }
            } else if total_column {
                result.extend(std::iter::repeat_n(Variant::Empty, output_value_count));
            }
        }
        Ok(())
    };
    for (row_index, row_key) in row_keys.iter().enumerate() {
        if row_total_depth == -2
            && (row_index == 0
                || row_keys[row_index - 1][..row_cols - 1] != row_key[..row_cols - 1])
        {
            emit_subtotal(result.as_mut(), &row_key[..row_cols - 1])?;
        }
        if reducer_vertical {
            for reducer in &reducers {
                result.extend(row_key.clone());
                for segment in &col_segments {
                    for data_col in 0..data_cols {
                        result.push(aggregate_segment(
                            reducer,
                            Some(row_key.as_slice()),
                            segment,
                            data_col,
                        )?);
                    }
                }
                if row_total_depth != 0 {
                    for data_col in 0..data_cols {
                        result.push(aggregate(
                            reducer,
                            Some(row_key.as_slice()),
                            None,
                            data_col,
                        )?);
                    }
                } else if total_column {
                    result.extend(std::iter::repeat_n(Variant::Empty, output_value_count));
                }
            }
        } else {
            result.extend(row_key.clone());
            for segment in &col_segments {
                for reducer in &reducers {
                    for data_col in 0..data_cols {
                        result.push(aggregate_segment(
                            reducer,
                            Some(row_key.as_slice()),
                            segment,
                            data_col,
                        )?);
                    }
                }
            }
            if row_total_depth != 0 {
                for reducer in &reducers {
                    for data_col in 0..data_cols {
                        result.push(aggregate(
                            reducer,
                            Some(row_key.as_slice()),
                            None,
                            data_col,
                        )?);
                    }
                }
            } else if total_column {
                result.extend(std::iter::repeat_n(Variant::Empty, output_value_count));
            }
        }
        if row_total_depth == 2
            && (row_index + 1 == row_keys.len()
                || row_keys[row_index + 1][..row_cols - 1] != row_key[..row_cols - 1])
        {
            emit_subtotal(result.as_mut(), &row_key[..row_cols - 1])?;
        }
    }
    if col_total_depth > 0 {
        if reducer_vertical {
            for reducer in &reducers {
                if show_field_header_row {
                    result.push(Variant::Str("Total".into()));
                    result.extend(std::iter::repeat_n(Variant::Empty, row_cols - 1));
                } else {
                    result.extend(std::iter::repeat_n(Variant::Empty, row_cols));
                }
                for segment in &col_segments {
                    for data_col in 0..data_cols {
                        result.push(aggregate_segment(reducer, None, segment, data_col)?);
                    }
                }
                for data_col in 0..data_cols {
                    result.push(aggregate(reducer, None, None, data_col)?);
                }
            }
        } else {
            if show_field_header_row {
                result.push(Variant::Str("Total".into()));
                result.extend(std::iter::repeat_n(Variant::Empty, row_cols - 1));
            } else {
                result.extend(std::iter::repeat_n(Variant::Empty, row_cols));
            }
            for segment in &col_segments {
                for reducer in &reducers {
                    for data_col in 0..data_cols {
                        result.push(aggregate_segment(reducer, None, segment, data_col)?);
                    }
                }
            }
            for reducer in &reducers {
                for data_col in 0..data_cols {
                    result.push(aggregate(reducer, None, None, data_col)?);
                }
            }
        }
    }
    Ok(wrap_array(result))
}

pub(super) fn func_filter(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("FILTER requires at least 2 arguments".into());
    }
    let include = eval_as_bool_array(&args[1], cells)?;

    let data_values = flatten_array_vals(collect_values(&args[0], cells)?);
    let (data_rows, data_cols) = array_shape_for_expr(&args[0], cells, data_values.len());
    let (include_rows, include_cols) = array_shape_for_expr(&args[1], cells, include.len());
    // `include` picks rows when it is a column as tall as the data, columns
    // when it is a row as wide as the data. A one-row or one-column source
    // takes a vector of its length whichever way it lies, since the shape
    // of a computed include vector is not always known.
    let row_include = include.len() == data_rows
        && ((include_rows == data_rows && include_cols == 1) || data_cols == 1);
    let column_include = !row_include
        && include.len() == data_cols
        && ((include_rows == 1 && include_cols == data_cols) || data_rows == 1);
    if !row_include && !column_include {
        return Err(if matches!(args[0], FormulaExpr::Range { .. }) {
            format!(
                "FILTER: data has {} rows but include has {} elements",
                data_rows,
                include.len()
            )
        } else {
            format!(
                "FILTER: 2D data requires a {}-row or {}-column include vector",
                data_rows, data_cols
            )
        });
    }
    let mut result = Vec::new();
    for (row, values) in data_values.chunks(data_cols.max(1)).enumerate() {
        if row_include && !include[row] {
            continue;
        }
        for (col, value) in values.iter().enumerate() {
            if !column_include || include[col] {
                result.push(value.clone());
            }
        }
    }
    if result.is_empty() {
        return if args.len() >= 3 {
            evaluate(&args[2], cells)
        } else {
            Ok(Variant::Error(ExcelError::NA))
        };
    }
    Ok(wrap_array(result))
}

// ── UNIQUE ────────────────────────────────────────────────────────────────────

pub(super) fn func_unique(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("UNIQUE requires 1 argument".into());
    }
    let values = flatten_array_vals(collect_values(&args[0], cells)?);
    let (rows, cols) = array_shape_for_expr(&args[0], cells, values.len());
    // UNIQUE(array, [by_col], [exactly_once]) -- by_col is the second
    // argument, exactly_once the third (an omitted argument is FALSE).
    let flag = |index: usize| -> Result<bool, String> {
        match args.get(index) {
            None | Some(FormulaExpr::Omitted) => Ok(false),
            Some(arg) => Ok(is_truthy(&evaluate(arg, cells)?)),
        }
    };
    let by_col = flag(1)?;
    let exactly_once = flag(2)?;
    if rows > 1 && cols > 1 {
        let outer = if by_col { cols } else { rows };
        let inner = if by_col { rows } else { cols };
        let mut groups: Vec<Vec<Variant>> = Vec::new();
        let mut counts: Vec<usize> = Vec::new();
        for index in 0..outer {
            let group: Vec<Variant> = if by_col {
                (0..inner)
                    .map(|offset| values[offset * cols + index].clone())
                    .collect()
            } else {
                values[index * cols..(index + 1) * cols].to_vec()
            };
            if let Some(existing) = groups.iter().position(|candidate| {
                candidate.len() == group.len()
                    && candidate
                        .iter()
                        .zip(&group)
                        .all(|(left, right)| variant_eq(left, right))
            }) {
                counts[existing] += 1;
            } else {
                groups.push(group);
                counts.push(1);
            }
        }
        let selected: Vec<Vec<Variant>> = groups
            .into_iter()
            .zip(counts)
            .filter(|(_, count)| !exactly_once || *count == 1)
            .map(|(group, _)| group)
            .collect();
        let mut result = Vec::new();
        if by_col {
            for row in 0..selected.first().map_or(0, Vec::len) {
                for group in &selected {
                    result.push(group[row].clone());
                }
            }
        } else {
            for group in selected {
                result.extend(group);
            }
        }
        return Ok(wrap_array(result));
    }
    // Collect non-empty values with their original positions
    let mut indexed: Vec<(Variant, usize)> = values
        .into_iter()
        .enumerate()
        .filter(|(_, v)| !matches!(v, Variant::Empty))
        .map(|(i, v)| (v, i))
        .collect();
    // Sort by (value, original_index) so equal values have lowest index first
    indexed.sort_by(|(a, ai), (b, bi)| {
        variant_cmp(a, b)
            .unwrap_or(Ordering::Equal)
            .then(ai.cmp(bi))
    });
    if exactly_once {
        // Keep only values whose group (equal neighbours after the sort)
        // has a single member.
        let mut once = Vec::with_capacity(indexed.len());
        let mut start = 0;
        while start < indexed.len() {
            let mut end = start + 1;
            while end < indexed.len() && variant_eq(&indexed[start].0, &indexed[end].0) {
                end += 1;
            }
            if end - start == 1 {
                once.push(indexed[start].clone());
            }
            start = end;
        }
        indexed = once;
    }
    // Dedup by value — keeps first occurrence (lowest original index) of each group
    indexed.dedup_by(|(a, _), (b, _)| variant_eq(a, b));
    // Restore original insertion order
    indexed.sort_by_key(|(_, i)| *i);
    Ok(wrap_array(indexed.into_iter().map(|(v, _)| v).collect()))
}

// ── SORT ──────────────────────────────────────────────────────────────────────

pub(super) fn func_sort(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("SORT requires 1 argument".into());
    }
    let vals = flatten_array_vals(collect_values(&args[0], cells)?);
    let (rows, cols) = array_shape_for_expr(&args[0], cells, vals.len());
    if rows > 1 && cols > 1 {
        let sort_index = if args.len() >= 2 {
            match evaluate(&args[1], cells)? {
                Variant::Integer(value) => value,
                Variant::Float(value)
                    if value.is_finite()
                        && value.fract() == 0.0
                        && value >= i64::MIN as f64
                        && value <= i64::MAX as f64 =>
                {
                    value as i64
                }
                _ => return Ok(Variant::Error(ExcelError::Value)),
            }
        } else {
            1
        };
        let order = if args.len() >= 3 {
            match evaluate(&args[2], cells)? {
                Variant::Integer(value) if value == 1 || value == -1 => value,
                Variant::Float(value) if value == 1.0 || value == -1.0 => value as i64,
                _ => return Ok(Variant::Error(ExcelError::Value)),
            }
        } else {
            1
        };
        let by_col = if args.len() >= 4 {
            is_truthy(&evaluate(&args[3], cells)?)
        } else {
            false
        };
        let limit = if by_col { rows } else { cols };
        if sort_index < 1 || sort_index > limit as i64 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let key = (sort_index - 1) as usize;
        let mut indices: Vec<usize> = (0..if by_col { cols } else { rows }).collect();
        indices.sort_by(|&left, &right| {
            let (left_index, right_index) = if by_col {
                (key * cols + left, key * cols + right)
            } else {
                (left * cols + key, right * cols + key)
            };
            let cmp = variant_cmp(&vals[left_index], &vals[right_index])
                .unwrap_or_else(|_| to_str(&vals[left_index]).cmp(&to_str(&vals[right_index])));
            if order < 0 { cmp.reverse() } else { cmp }
        });
        let mut result = Vec::with_capacity(vals.len());
        if by_col {
            for row in 0..rows {
                for &col in &indices {
                    result.push(vals[row * cols + col].clone());
                }
            }
        } else {
            for &row in &indices {
                result.extend(vals[row * cols..(row + 1) * cols].iter().cloned());
            }
        }
        return Ok(wrap_array(result));
    }
    let order = if args.len() >= 3 {
        match evaluate(&args[2], cells)? {
            Variant::Integer(value) if value == 1 || value == -1 => value,
            Variant::Float(value) if value == 1.0 || value == -1.0 => value as i64,
            _ => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        1
    };
    // Each value is converted once, not at every comparison.
    let mut keyed: Vec<(f64, Variant)> = vals
        .into_iter()
        .map(|v| (to_float(&v).unwrap_or(f64::INFINITY), v))
        .collect();
    keyed.sort_by(|a, b| {
        let o = a.0.partial_cmp(&b.0).unwrap_or(Ordering::Equal);
        if order < 0 { o.reverse() } else { o }
    });
    Ok(wrap_array(keyed.into_iter().map(|(_, v)| v).collect()))
}

/// The values as numbers when `variant_cmp` would compare every pair of them
/// as numbers, so a sort can compare those instead.
fn numeric_sort_keys(values: &[Variant]) -> Option<Vec<f64>> {
    values
        .iter()
        .map(|value| match value {
            Variant::Integer(_)
            | Variant::Float(_)
            | Variant::Currency(_)
            | Variant::Boolean(_)
            | Variant::Date(_)
            | Variant::Empty => to_float(value).ok().filter(|n| !n.is_nan()),
            _ => None,
        })
        .collect()
}

// ── SORTBY ────────────────────────────────────────────────────────────────────

pub(super) fn func_sortby(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("SORTBY requires at least 2 arguments".into());
    }
    let data = flatten_array_vals(collect_values(&args[0], cells)?);
    let (rows, cols) = array_shape_for_expr(&args[0], cells, data.len());
    if rows > 1 && cols > 1 {
        let mut sort_keys = Vec::new();
        let mut key_arg = 1;
        while key_arg < args.len() {
            let key_values = flatten_array_vals(collect_values(&args[key_arg], cells)?);
            let (key_rows, key_cols) =
                array_shape_for_expr(&args[key_arg], cells, key_values.len());
            if key_rows != rows || key_cols != 1 {
                return Err(
                    "SORTBY: 2D data requires one-column sort-by arrays with equal rows".into(),
                );
            }
            let key_order = match args.get(key_arg + 1) {
                Some(arg) => match evaluate(arg, cells)? {
                    Variant::Integer(value) if value == 1 || value == -1 => value,
                    Variant::Float(value) if value == 1.0 || value == -1.0 => value as i64,
                    _ => return Ok(Variant::Error(ExcelError::Value)),
                },
                None => 1,
            };
            sort_keys.push((key_values, key_order));
            key_arg += 2;
        }
        let mut indices: Vec<usize> = (0..rows).collect();
        indices.sort_by(|&left, &right| {
            for (key_values, key_order) in &sort_keys {
                let cmp = variant_cmp(&key_values[left], &key_values[right])
                    .unwrap_or_else(|_| to_str(&key_values[left]).cmp(&to_str(&key_values[right])));
                let cmp = if *key_order < 0 { cmp.reverse() } else { cmp };
                if cmp != Ordering::Equal {
                    return cmp;
                }
            }
            Ordering::Equal
        });
        let mut result = Vec::with_capacity(data.len());
        for row in indices {
            result.extend(data[row * cols..(row + 1) * cols].iter().cloned());
        }
        return Ok(wrap_array(result));
    }
    let mut sort_keys = Vec::new();
    let mut key_arg = 1;
    while key_arg < args.len() {
        let key_values = flatten_array_vals(collect_values(&args[key_arg], cells)?);
        if data.len() != key_values.len() {
            return Err("SORTBY: data and sort-by arrays must have equal length".into());
        }
        let key_order = match args.get(key_arg + 1) {
            Some(arg) => match evaluate(arg, cells)? {
                Variant::Integer(value) if value == 1 || value == -1 => value,
                Variant::Float(value) if value == 1.0 || value == -1.0 => value as i64,
                _ => return Ok(Variant::Error(ExcelError::Value)),
            },
            None => 1,
        };
        sort_keys.push((key_values, key_order));
        key_arg += 2;
    }
    let numbers: Vec<Option<Vec<f64>>> = sort_keys
        .iter()
        .map(|(values, _)| numeric_sort_keys(values))
        .collect();
    let mut indexed: Vec<usize> = (0..data.len()).collect();
    indexed.sort_by(|&a, &b| {
        for ((key_values, key_order), numbers) in sort_keys.iter().zip(&numbers) {
            let ordering = match numbers {
                Some(keys) => keys[a].partial_cmp(&keys[b]).unwrap_or(Ordering::Equal),
                None => variant_cmp(&key_values[a], &key_values[b])
                    .unwrap_or_else(|_| to_str(&key_values[a]).cmp(&to_str(&key_values[b]))),
            };
            let ordering = if *key_order < 0 {
                ordering.reverse()
            } else {
                ordering
            };
            if ordering != Ordering::Equal {
                return ordering;
            }
        }
        Ordering::Equal
    });
    let result: Vec<Variant> = indexed.iter().map(|&i| data[i].clone()).collect();
    Ok(wrap_array(result))
}

// ── SEQUENCE ──────────────────────────────────────────────────────────────────

pub(super) fn func_sequence(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("SEQUENCE requires at least 1 argument".into());
    }
    // an omitted dimension is 1, as in Excel
    let dimension = |arg: &FormulaExpr| -> Result<usize, String> {
        if matches!(arg, FormulaExpr::Omitted) {
            return Ok(1);
        }
        match evaluate(arg, cells)? {
            Variant::Integer(value) if value > 0 => {
                usize::try_from(value).map_err(|_| "SEQUENCE dimension is too large".to_string())
            }
            Variant::Float(value) if value.is_finite() && value.fract() == 0.0 && value > 0.0 => {
                if value > usize::MAX as f64 {
                    Err("SEQUENCE dimension is too large".into())
                } else {
                    Ok(value as usize)
                }
            }
            _ => Err("SEQUENCE dimensions must be positive integers".into()),
        }
    };
    let rows = dimension(&args[0])?;
    let cols = if args.len() >= 2 {
        dimension(&args[1])?
    } else {
        1usize
    };
    let start = match args.get(2) {
        Some(arg) if !matches!(arg, FormulaExpr::Omitted) => to_float(&evaluate(arg, cells)?)?,
        _ => 1.0,
    };
    let step = match args.get(3) {
        Some(arg) if !matches!(arg, FormulaExpr::Omitted) => to_float(&evaluate(arg, cells)?)?,
        _ => 1.0,
    };
    let count = rows
        .checked_mul(cols)
        .ok_or_else(|| "SEQUENCE dimensions are too large".to_string())?;
    if count > MAX_ARRAY_ELEMENTS {
        return Err("SEQUENCE dimensions exceed the element limit".into());
    }
    let result: Vec<Variant> = (0..count)
        .map(|i| as_integer_if_whole(start + i as f64 * step))
        .collect();
    Ok(wrap_array(result))
}

// ── TRANSPOSE ─────────────────────────────────────────────────────────────────

pub(super) fn func_transpose(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("TRANSPOSE requires 1 argument".into());
    }
    match &args[0] {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            let rows = (*r2 - *r1 + 1) as usize;
            let cols = (*c2 - *c1 + 1) as usize;
            if array_too_large(rows, cols) {
                return Ok(Variant::Error(ExcelError::Num));
            }
            let mut result = vec![Variant::Empty; rows * cols];
            for (ri, row) in (*r1..=*r2).enumerate() {
                for (ci, col) in (*c1..=*c2).enumerate() {
                    result[ci * rows + ri] = cell_val(cells, row, col);
                }
            }
            Ok(wrap_array(result))
        }
        _ => match evaluate(&args[0], cells)? {
            Variant::Array(values) => {
                let (rows, cols) = array_shape_for_expr(&args[0], cells, values.len());
                if rows == 0 || cols == 0 || rows.checked_mul(cols) != Some(values.len()) {
                    return Ok(Variant::Error(ExcelError::Value));
                }
                let mut result = vec![Variant::Empty; values.len()];
                for row in 0..rows {
                    for col in 0..cols {
                        result[col * rows + row] = values[row * cols + col].clone();
                    }
                }
                Ok(wrap_array(result))
            }
            value => Ok(value),
        },
    }
}

pub(super) fn matrix_arg(
    expr: &FormulaExpr,
    cells: &CellMap,
    name: &str,
) -> Result<(Vec<Variant>, usize, usize), String> {
    let values = flatten_array_vals(collect_values(expr, cells)?);
    let (rows, cols) = array_shape_for_expr(expr, cells, values.len());
    if rows == 0 || cols == 0 || rows.checked_mul(cols) != Some(values.len()) {
        return Err(format!("{name}: array must be rectangular"));
    }
    Ok((values, rows, cols))
}

pub(super) fn func_munit(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("MUNIT requires 1 argument".into());
    }
    let n = to_float(&evaluate(&args[0], cells)?)?;
    if !n.is_finite() || n.fract() != 0.0 || n <= 0.0 || n > 4096.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let n = n as usize;
    let mut result = vec![Variant::Integer(0); n * n];
    for i in 0..n {
        result[i * n + i] = Variant::Integer(1);
    }
    Ok(wrap_array(result))
}

pub(super) fn func_mmult(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("MMULT requires 2 arguments".into());
    }
    let (left, rows, inner) = matrix_arg(&args[0], cells, "MMULT")?;
    let (right, inner_right, cols) = matrix_arg(&args[1], cells, "MMULT")?;
    if inner != inner_right {
        return Ok(Variant::Error(ExcelError::Value));
    }
    if array_too_large(rows, cols)
        || rows.saturating_mul(cols).saturating_mul(inner) > MAX_PAIR_WORK
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut result = Vec::with_capacity(rows * cols);
    for r in 0..rows {
        check_formula_deadline()?;
        for c in 0..cols {
            let mut value = 0.0;
            for k in 0..inner {
                value += to_float(&left[r * inner + k])? * to_float(&right[k * cols + c])?;
            }
            result.push(as_integer_if_whole(value));
        }
    }
    Ok(wrap_array(result))
}

pub(super) fn matrix_numeric(
    expr: &FormulaExpr,
    cells: &CellMap,
    name: &str,
) -> Result<(Vec<f64>, usize), String> {
    let (values, rows, cols) = matrix_arg(expr, cells, name)?;
    if rows != cols {
        return Err(format!("{name}: matrix must be square"));
    }
    Ok((
        values.iter().map(to_float).collect::<Result<Vec<_>, _>>()?,
        rows,
    ))
}

pub(super) fn func_mdeterm(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("MDETERM requires 1 argument".into());
    }
    let (mut matrix, n) = matrix_numeric(&args[0], cells, "MDETERM")?;
    if n.saturating_pow(3) > MAX_PAIR_WORK {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut determinant = 1.0;
    for pivot in 0..n {
        check_formula_deadline()?;
        let Some(row) = (pivot..n).max_by(|a, b| {
            matrix[*a * n + pivot]
                .abs()
                .total_cmp(&matrix[*b * n + pivot].abs())
        }) else {
            unreachable!()
        };
        // Like Excel, only an exact zero pivot makes the determinant zero.
        if matrix[row * n + pivot] == 0.0 {
            return Ok(Variant::Integer(0));
        }
        if row != pivot {
            for col in 0..n {
                matrix.swap(pivot * n + col, row * n + col);
            }
            determinant = -determinant;
        }
        let diagonal = matrix[pivot * n + pivot];
        determinant *= diagonal;
        for row in (pivot + 1)..n {
            let factor = matrix[row * n + pivot] / diagonal;
            for col in (pivot + 1)..n {
                matrix[row * n + col] -= factor * matrix[pivot * n + col];
            }
        }
    }
    Ok(as_integer_if_whole(determinant))
}

pub(super) fn func_minverse(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("MINVERSE requires 1 argument".into());
    }
    let (matrix, n) = matrix_numeric(&args[0], cells, "MINVERSE")?;
    if n.saturating_pow(3) > MAX_PAIR_WORK {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut augmented = vec![0.0; n * n * 2];
    for r in 0..n {
        for c in 0..n {
            augmented[r * 2 * n + c] = matrix[r * n + c];
            augmented[r * 2 * n + n + c] = if r == c { 1.0 } else { 0.0 };
        }
    }
    for pivot in 0..n {
        check_formula_deadline()?;
        let Some(row) = (pivot..n).max_by(|a, b| {
            augmented[*a * 2 * n + pivot]
                .abs()
                .total_cmp(&augmented[*b * 2 * n + pivot].abs())
        }) else {
            unreachable!()
        };
        if augmented[row * 2 * n + pivot].abs() < 1e-14 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        if row != pivot {
            for c in 0..2 * n {
                augmented.swap(pivot * 2 * n + c, row * 2 * n + c);
            }
        }
        let diagonal = augmented[pivot * 2 * n + pivot];
        for c in 0..2 * n {
            augmented[pivot * 2 * n + c] /= diagonal;
        }
        for r in 0..n {
            if r != pivot {
                let factor = augmented[r * 2 * n + pivot];
                for c in 0..2 * n {
                    augmented[r * 2 * n + c] -= factor * augmented[pivot * 2 * n + c];
                }
            }
        }
    }
    let mut result = Vec::with_capacity(n * n);
    for r in 0..n {
        for c in 0..n {
            result.push(as_integer_if_whole(augmented[r * 2 * n + n + c]));
        }
    }
    Ok(wrap_array(result))
}
