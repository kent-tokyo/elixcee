//! Answers without reading every cell back: grouped totals and goal seek.

use std::collections::BTreeMap;
use std::time::{Duration, Instant};

use elixcee::vm::{Variant, Vm};
use serde_json::{Map, Value, json};

use super::{Server, ToolResult, opt_number, prop, tool};
use crate::{
    ToolError, opt_str, opt_str_list, opt_u64, parse_cell, range_text, req_str, variant_to_json,
};

const MAX_GROUPS: usize = 10_000;

pub(super) fn definitions() -> Vec<Value> {
    let mut summarize = tool(
        "summarize_range",
        "Summarize a table",
        "Filter, group and total a table with a header row, and get only the result. Use it \
         instead of reading large ranges. Columns are named by their header text.",
        json!({
            "range": prop("string", "A1 range including the header row. Defaults to the used range."),
            "where": { "type": "array", "items": { "type": "object", "properties": { "column": { "type": "string" }, "op": { "type": "string", "enum": ["=", "!=", ">", ">=", "<", "<=", "contains"] }, "value": {} }, "required": ["column", "value"] }, "description": "Rows must meet every condition." },
            "group_by": { "type": "array", "items": { "type": "string" }, "description": "Headers to group on; omit for one total." },
            "totals": { "type": "array", "items": { "type": "object", "properties": { "column": { "type": "string" }, "agg": { "type": "string", "enum": ["sum", "count", "avg", "min", "max", "distinct"] } }, "required": ["column", "agg"] }, "description": "What to compute per group. Row counts are always included." },
            "sort_by": prop("integer", "Order groups by this 0-based entry of totals, largest first."),
            "limit": prop("integer", "Most groups returned (default 100)."),
        }),
        &[],
        false,
    );
    summarize["annotations"]["readOnlyHint"] = json!(true);
    vec![
        summarize,
        tool(
            "goal_seek",
            "Goal seek",
            "Find the value of changing_cell that makes the formula in cell equal target, and \
             keep it.",
            json!({
                "cell": prop("string", "Formula cell, e.g. \"B5\"."),
                "target": prop("number", "Value it should reach."),
                "changing_cell": prop("string", "Input cell to change."),
                "tolerance": prop("number", "Default 1e-6."),
            }),
            &["cell", "target", "changing_cell"],
            false,
        ),
    ]
}

fn number(value: &Variant) -> Option<f64> {
    match value {
        Variant::Integer(i) => Some(*i as f64),
        Variant::Float(f) => Some(*f),
        Variant::Date(d) => Some(*d as f64),
        _ => None,
    }
}

fn matches(value: &Variant, op: &str, want: &Value) -> bool {
    let shown = variant_to_json(value);
    let text = match &shown {
        Value::String(s) => s.to_lowercase(),
        Value::Null => String::new(),
        other => other.to_string(),
    };
    let wanted = match want {
        Value::String(s) => s.to_lowercase(),
        other => other.to_string(),
    };
    if op == "contains" {
        return text.contains(&wanted);
    }
    let ordering = match (number(value), want.as_f64()) {
        (Some(a), Some(b)) => a.partial_cmp(&b),
        // A number compared with text never orders.
        (None, Some(_)) => None,
        _ => Some(text.cmp(&wanted)),
    };
    match (op, ordering) {
        ("!=", o) => o != Some(std::cmp::Ordering::Equal),
        (_, None) => false,
        ("=", Some(o)) => o.is_eq(),
        (">", Some(o)) => o.is_gt(),
        (">=", Some(o)) => o.is_ge(),
        ("<", Some(o)) => o.is_lt(),
        ("<=", Some(o)) => o.is_le(),
        _ => false,
    }
}

#[derive(Default, Clone)]
struct Total {
    sum: f64,
    count: u64,
    filled: u64,
    min: Option<f64>,
    max: Option<f64>,
    distinct: std::collections::BTreeSet<String>,
}

impl Total {
    fn add(&mut self, value: &Variant, distinct: bool) {
        if !matches!(value, Variant::Empty | Variant::Null) {
            self.filled += 1;
            if distinct {
                self.distinct.insert(variant_to_json(value).to_string());
            }
        }
        if let Some(n) = number(value) {
            self.sum += n;
            self.count += 1;
            self.min = Some(self.min.map_or(n, |m| m.min(n)));
            self.max = Some(self.max.map_or(n, |m| m.max(n)));
        }
    }

    fn value(&self, agg: &str) -> Value {
        let float = |f: Option<f64>| f.map_or(Value::Null, |f| variant_to_json(&Variant::Float(f)));
        match agg {
            "sum" => float(Some(self.sum)),
            "count" => json!(self.filled),
            "distinct" => json!(self.distinct.len()),
            "avg" => float((self.count > 0).then_some(self.sum / self.count as f64)),
            "min" => float(self.min),
            _ => float(self.max),
        }
    }
}

pub(super) fn summarize_range(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let limit = opt_u64(args, "limit")?.unwrap_or(100).min(1_000) as usize;
    let sort_by = opt_u64(args, "sort_by")?.map(|n| n as usize);
    let group_by = opt_str_list(args, "group_by")?;
    let workbook = server.workbook(args)?;
    let vm = &workbook.vm;
    let (key, range) = super::sheet_and_range(vm, args, "range")?;
    let ((r1, c1), (r2, c2)) = match range {
        Some(range) => crate::parse_range(&range)?,
        None => crate::used_range(vm, &key).ok_or("the sheet is empty")?,
    };
    let cells = vm.get_sheet_cells(&key).ok_or("the sheet is empty")?;
    let at = |r: u32, c: u32| {
        cells
            .get(&(r, c))
            .map_or(&Variant::Empty, |cell| &cell.value)
    };
    // A range taller than the data holds nothing below the last used row.
    let last = crate::used_range(vm, &key).map_or(r1, |(_, end)| end.0);
    let r2 = r2.min(last.max(r1));
    let headers: Vec<String> = (c1..=c2)
        .map(|c| match variant_to_json(at(r1, c)) {
            Value::String(s) => s,
            Value::Null => String::new(),
            other => other.to_string(),
        })
        .collect();
    let column = |name: &str| -> Result<u32, ToolError> {
        headers
            .iter()
            .position(|h| h.trim().eq_ignore_ascii_case(name.trim()))
            .map(|i| c1 + i as u32)
            .ok_or_else(|| {
                format!("no column '{name}'; the headers are {}", headers.join(", ")).into()
            })
    };
    let mut conditions = Vec::new();
    if let Some(Value::Array(items)) = args.get("where") {
        for item in items {
            let item = item.as_object().ok_or("each condition is an object")?;
            let op = opt_str(item, "op")?.unwrap_or("=");
            if !["=", "!=", ">", ">=", "<", "<=", "contains"].contains(&op) {
                return Err(format!("unknown operator '{op}'").into());
            }
            let value = item.get("value").cloned().unwrap_or(Value::Null);
            conditions.push((column(req_str(item, "column")?)?, op.to_string(), value));
        }
    }
    let mut totals = Vec::new();
    if let Some(Value::Array(items)) = args.get("totals") {
        for item in items {
            let item = item.as_object().ok_or("each total is an object")?;
            let agg = req_str(item, "agg")?;
            if !["sum", "count", "avg", "min", "max", "distinct"].contains(&agg) {
                return Err(format!("unknown aggregate '{agg}'").into());
            }
            let name = req_str(item, "column")?;
            totals.push((column(name)?, name.to_string(), agg.to_string()));
        }
    }
    let groups_on = group_by
        .iter()
        .map(|name| column(name))
        .collect::<Result<Vec<_>, _>>()?;

    // Group key text -> (values shown, rows, totals); insertion order kept.
    let mut index: BTreeMap<String, usize> = BTreeMap::new();
    let mut groups: Vec<(Vec<Value>, u64, Vec<Total>)> = Vec::new();
    let mut matched = 0u64;
    for r in r1 + 1..=r2 {
        if (c1..=c2).all(|c| matches!(at(r, c), Variant::Empty))
            || !conditions
                .iter()
                .all(|(c, op, value)| matches(at(r, *c), op, value))
        {
            continue;
        }
        matched += 1;
        let shown: Vec<Value> = groups_on
            .iter()
            .map(|&c| variant_to_json(at(r, c)))
            .collect();
        let id = Value::Array(shown.clone()).to_string();
        let slot = match index.get(&id) {
            Some(&slot) => slot,
            None => {
                if groups.len() >= MAX_GROUPS {
                    return Err("more than 10000 groups; group on fewer columns".into());
                }
                index.insert(id, groups.len());
                groups.push((shown, 0, vec![Total::default(); totals.len()]));
                groups.len() - 1
            }
        };
        let group = &mut groups[slot];
        group.1 += 1;
        for (total, (c, _, agg)) in group.2.iter_mut().zip(&totals) {
            total.add(at(r, *c), agg == "distinct");
        }
    }
    if let Some(i) = sort_by {
        if i >= totals.len() {
            return Err("sort_by is not an entry of totals".into());
        }
        let agg = totals[i].2.clone();
        groups.sort_by(|a, b| {
            let key = |g: &(Vec<Value>, u64, Vec<Total>)| g.2[i].value(&agg).as_f64();
            key(b)
                .partial_cmp(&key(a))
                .unwrap_or(std::cmp::Ordering::Equal)
        });
    }
    let mut columns: Vec<String> = group_by.clone();
    columns.push("rows".into());
    columns.extend(totals.iter().map(|(_, name, agg)| format!("{agg}({name})")));
    let rows: Vec<Value> = groups
        .iter()
        .take(limit)
        .map(|(shown, count, values)| {
            let mut row = shown.clone();
            row.push(json!(count));
            row.extend(
                values
                    .iter()
                    .zip(&totals)
                    .map(|(t, (_, _, agg))| t.value(agg)),
            );
            Value::Array(row)
        })
        .collect();
    Ok(json!({
        "range": range_text(r1, c1, r2, c2),
        "matched_rows": matched,
        "groups": groups.len(),
        "columns": columns,
        "rows": rows,
    }))
}

/// Set the input, recalculate and return the formula's number.
fn evaluate(
    vm: &mut Vm,
    (key, input): (&str, (u32, u32)),
    (out_key, output): (&str, (u32, u32)),
    x: f64,
) -> Result<f64, ToolError> {
    let active = std::mem::replace(&mut vm.active_sheet, key.to_string());
    let set = vm.set_cell_value(input.0, input.1, Variant::Float(x));
    vm.active_sheet = active;
    set?;
    vm.recalculate_all_with_spills()
        .map_err(|e| format!("recalculation failed: {e}"))?;
    vm.get_sheet_cells(out_key)
        .and_then(|cells| cells.get(&output))
        .and_then(|cell| number(&cell.value))
        .ok_or_else(|| "the formula cell does not give a number".into())
}

pub(super) fn goal_seek(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let goal = opt_number(args, "target")?.ok_or("target is required")?;
    let tolerance = opt_number(args, "tolerance")?.unwrap_or(1e-6).abs();
    let timeout = Duration::from_millis(server.config.default_timeout_ms);
    let workbook = server.workbook_mut(args)?;
    let mut draft = workbook.vm.fork();
    draft.deadline = Some(Instant::now() + timeout);
    let (out_key, cell) = super::sheet_and_range(&draft, args, "cell")?;
    let (in_key, changing) = super::sheet_and_range(&draft, args, "changing_cell")?;
    let cell = cell.ok_or("cell is required")?;
    let changing = changing.ok_or("changing_cell is required")?;
    let output = parse_cell(&cell).ok_or_else(|| format!("'{cell}' is not a cell"))?;
    let input = parse_cell(&changing).ok_or_else(|| format!("'{changing}' is not a cell"))?;
    let get = |vm: &Vm, key: &str, pos: (u32, u32)| {
        vm.get_sheet_cells(key)
            .and_then(|cells| cells.get(&pos))
            .map(|c| (c.value.clone(), c.formula.is_some()))
    };
    if !get(&draft, &out_key, output).is_some_and(|c| c.1) {
        return Err("cell must hold a formula".into());
    }
    let start = match get(&draft, &in_key, input) {
        Some((_, true)) => return Err("changing_cell must not hold a formula".into()),
        Some((value, _)) => number(&value).unwrap_or(0.0),
        None => 0.0,
    };

    // Secant steps from the current value.
    let input = (in_key.as_str(), input);
    let output = (out_key.as_str(), output);
    let mut x0 = start;
    let mut y0 = evaluate(&mut draft, input, output, x0)? - goal;
    let mut x1 = if start == 0.0 { 1.0 } else { start * 1.01 };
    let mut y1 = evaluate(&mut draft, input, output, x1)? - goal;
    let mut steps = 2;
    while y1.abs() > tolerance && steps < 100 {
        let slope = (y1 - y0) / (x1 - x0);
        let next = if slope != 0.0 && slope.is_finite() {
            x1 - y1 / slope
        } else {
            // A flat stretch: widen the search.
            x1 + (x1 - x0) * 2.0
        };
        if !next.is_finite() {
            break;
        }
        (x0, y0) = (x1, y1);
        x1 = next;
        y1 = evaluate(&mut draft, input, output, x1)? - goal;
        steps += 1;
    }
    if y1.abs() > tolerance {
        return Err(format!("no value found after {steps} steps").into());
    }
    draft.deadline = None;
    workbook.vm = draft;
    Ok(json!({
        "ok": true,
        "value": variant_to_json(&Variant::Float(x1)),
        "result": variant_to_json(&Variant::Float(y1 + goal)),
        "steps": steps,
    }))
}
