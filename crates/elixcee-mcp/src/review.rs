//! Reading a workbook's structure, checking it, and editing rows and columns
//! with the effect shown first.

use std::time::{Duration, Instant};

use elixcee::analysis::{self, StructuralChange};
use serde_json::{Map, Value, json};

use super::{
    Server, ToolError, ToolResult, opt_bool, opt_str, opt_u64, parse_range, range_text, req_str,
    safety, sheet_title, split_sheet, variant_to_json,
};

/// How many differences `verify_workbook` looks through.
const MAX_VERIFY_CHANGES: usize = 1000;

fn parsed(json: &str) -> Result<Value, ToolError> {
    serde_json::from_str(json).map_err(|e| format!("internal error: {e}").into())
}

fn operation(args: &Map<String, Value>) -> Result<StructuralChange, ToolError> {
    let number = |key: &str, default: Option<u64>| -> Result<u32, ToolError> {
        let value = opt_u64(args, key)?
            .or(default)
            .ok_or_else(|| format!("{key} is required"))?;
        u32::try_from(value).map_err(|_| format!("{key} is too large").into())
    };
    let (at, count) = (number("index", None)?, number("count", Some(1))?);
    Ok(match req_str(args, "operation")? {
        "insert_rows" => StructuralChange::InsertRows { at, count },
        "delete_rows" => StructuralChange::DeleteRows { at, count },
        "insert_columns" => StructuralChange::InsertColumns { at, count },
        "delete_columns" => StructuralChange::DeleteColumns { at, count },
        _ => {
            return Err(
                "operation must be insert_rows, delete_rows, insert_columns or delete_columns"
                    .into(),
            );
        }
    })
}

impl Server {
    pub(super) fn inspect_workbook(&mut self, args: &Map<String, Value>) -> ToolResult {
        let sheet = opt_str(args, "sheet")?;
        let workbook = self.workbook(args)?;
        let sheets = analysis::inspect(&workbook.vm, sheet)?
            .iter()
            .map(|s| parsed(&s.to_json()))
            .collect::<Result<Vec<_>, _>>()?;
        let mut names: Vec<(String, String)> = workbook
            .vm
            .defined_names()
            .unwrap_or_default()
            .into_iter()
            .collect();
        names.sort();
        let names: Map<String, Value> = names
            .into_iter()
            .map(|(k, v)| (k, Value::String(v)))
            .collect();
        Ok(json!({ "sheets": sheets, "names": names }))
    }

    pub(super) fn trace_cell(&mut self, args: &Map<String, Value>) -> ToolResult {
        let depth = opt_u64(args, "depth")?.unwrap_or(3).min(20) as usize;
        let (sheet, cell) = split_sheet(Some(req_str(args, "cell")?), opt_str(args, "sheet")?);
        let (at, _) = parse_range(&cell.ok_or("cell is required")?)?;
        let workbook = self.workbook(args)?;
        parsed(&analysis::trace(&workbook.vm, sheet.as_deref(), at, depth)?.to_json())
    }

    pub(super) fn suggest_formula(&mut self, args: &Map<String, Value>) -> ToolResult {
        let max_chars = opt_u64(args, "max_context_chars")?
            .unwrap_or(2000)
            .min(20_000) as usize;
        let (sheet, cell) = split_sheet(Some(req_str(args, "cell")?), opt_str(args, "sheet")?);
        let (at, _) = parse_range(&cell.ok_or("cell is required")?)?;
        let workbook = self.workbook(args)?;
        let suggestions = analysis::suggest(&workbook.vm, sheet.as_deref(), at)?
            .iter()
            .map(|s| parsed(&s.to_json()))
            .collect::<Result<Vec<_>, _>>()?;
        let context = analysis::formula_context(&workbook.vm, sheet.as_deref(), at, max_chars)?;
        Ok(json!({ "suggestions": suggestions, "context": context }))
    }

    pub(super) fn audit_workbook(&mut self, args: &Map<String, Value>) -> ToolResult {
        let limit = opt_u64(args, "limit")?.unwrap_or(100) as usize;
        let workbook = self.workbook(args)?;
        let mut report = analysis::audit(&workbook.vm);
        report.findings.truncate(limit);
        parsed(&report.to_json())
    }

    pub(super) fn edit_structure(&mut self, args: &Map<String, Value>) -> ToolResult {
        let change = operation(args)?;
        let dry_run = opt_bool(args, "dry_run")?.unwrap_or(false);
        let allow_warnings = opt_bool(args, "allow_warnings")?.unwrap_or(false);
        let sheet = opt_str(args, "sheet")?;
        let timeout = Duration::from_millis(self.config.default_timeout_ms);
        let workbook = self.workbook_mut(args)?;
        let report = analysis::analyze_structural_edit(&workbook.vm, sheet, change)?;
        let safe = report.is_safe();
        let mut impact = parsed(&report.to_json())?;
        if dry_run {
            impact["applied"] = json!(false);
            return Ok(impact);
        }
        if !safe && !allow_warnings {
            return Err(ToolError {
                message: "not applied: the edit would change what some formulas mean. Fix them \
                          or pass allow_warnings: true"
                    .into(),
                detail: Some(json!({ "impact": impact })),
            });
        }
        if !workbook.extras.is_empty() {
            return Err(
                "save the workbook first: its new PivotTables and sparklines would not move \
                 with this edit"
                    .into(),
            );
        }
        let key = workbook.vm.resolve_sheet_key(sheet)?;
        let mut draft = workbook.vm.fork();
        change.apply(&mut draft, &key)?;
        draft.deadline = Some(Instant::now() + timeout);
        draft
            .recalculate_all_with_spills()
            .map_err(|e| format!("recalculation failed: {e}"))?;
        draft.deadline = None;
        workbook.vm = draft;
        impact["applied"] = json!(true);
        impact["sheet"] = json!(sheet_title(&workbook.vm, &key));
        Ok(impact)
    }

    pub(super) fn verify_workbook(&mut self, args: &Map<String, Value>) -> ToolResult {
        let expect = match args.get("expect") {
            None | Some(Value::Null) => Vec::new(),
            Some(Value::Array(items)) => items.clone(),
            Some(_) => return Err("expect must be a list".into()),
        };
        let no_errors = opt_bool(args, "no_errors")?.unwrap_or(false);
        let checkpoint = opt_str(args, "checkpoint")?;
        let allowed = super::opt_str_list(args, "allowed_changes")?;
        if expect.is_empty() && !no_errors && checkpoint.is_none() {
            return Err("give at least one of expect, no_errors or checkpoint".into());
        }
        let workbook = self.workbook(args)?;
        let vm = &workbook.vm;
        let mut failures: Vec<Value> = Vec::new();
        for item in &expect {
            let cell = item
                .get("cell")
                .and_then(Value::as_str)
                .ok_or("each expectation needs a cell")?;
            let (sheet, at) = split_sheet(Some(cell), None);
            let ((row, col), _) = parse_range(&at.ok_or("each expectation needs a cell")?)?;
            let key = vm.resolve_sheet_key(sheet.as_deref())?;
            let found = vm.get_sheet_cells(&key).and_then(|c| c.get(&(row, col)));
            if let Some(wanted) = item.get("value") {
                let actual = found.map_or(Value::Null, |c| variant_to_json(&c.value));
                let same = match (actual.as_f64(), wanted.as_f64()) {
                    (Some(a), Some(b)) => (a - b).abs() <= 1e-9 * a.abs().max(b.abs()).max(1.0),
                    _ => actual == *wanted,
                };
                if !same {
                    failures
                        .push(json!({ "cell": cell, "expected_value": wanted, "actual": actual }));
                }
            }
            if let Some(wanted) = item.get("formula").and_then(Value::as_str) {
                let actual = found.and_then(|c| c.formula.as_deref());
                let relative = |f: &str| analysis::relative_formula(f, row, col);
                let same = actual
                    .is_some_and(|a| relative(a).is_some() && relative(a) == relative(wanted));
                if !same {
                    failures.push(
                        json!({ "cell": cell, "expected_formula": wanted, "actual": actual }),
                    );
                }
            }
        }
        if no_errors {
            for title in vm.sheet_titles() {
                let Some(cells) = vm.get_sheet_cells(&title.to_lowercase()) else {
                    continue;
                };
                for (&(row, col), cell) in cells {
                    if matches!(cell.value, elixcee::vm::Variant::Error(_)) && failures.len() < 100
                    {
                        failures.push(json!({
                            "cell": format!("{title}!{}", range_text(row, col, row, col)),
                            "error": variant_to_json(&cell.value),
                        }));
                    }
                }
            }
        }
        if let Some(name) = checkpoint {
            let areas = allowed
                .iter()
                .map(|a| {
                    let (sheet, range) = split_sheet(Some(a), None);
                    let bounds = parse_range(&range.ok_or("empty range")?)?;
                    Ok((vm.resolve_sheet_key(sheet.as_deref())?, bounds))
                })
                .collect::<Result<Vec<_>, ToolError>>()?;
            let mut before = safety::checkpoint(&workbook.checkpoints, name)?.0.fork();
            let mut after = vm.fork();
            let report = analysis::diff(&mut before, &mut after);
            if report.total() > MAX_VERIFY_CHANGES {
                failures
                    .push(json!({ "error": "too many changes to check", "total": report.total() }));
            }
            for change in report.changes {
                let key = change.sheet.to_lowercase();
                let cell = parse_range(&change.at).ok().map(|(first, _)| first);
                let inside = cell.is_some_and(|(r, c)| {
                    areas.iter().any(|(sheet, ((r1, c1), (r2, c2)))| {
                        *sheet == key && (*r1..=*r2).contains(&r) && (*c1..=*c2).contains(&c)
                    })
                });
                // A result that follows from an unchanged formula is not an edit.
                let derived = matches!(change.kind, "value" | "type")
                    && cell.is_some_and(|at| {
                        let formula = |v: &elixcee::vm::Vm| {
                            v.get_sheet_cells(&key)
                                .and_then(|c| c.get(&at))
                                .and_then(|c| c.formula.clone())
                        };
                        formula(&after).is_some() && formula(&before) == formula(&after)
                    });
                if !inside && !derived && failures.len() < 100 {
                    failures.push(json!({
                        "unexpected_change": change.kind,
                        "sheet": change.sheet,
                        "at": change.at,
                    }));
                }
            }
        }
        Ok(json!({ "passed": failures.is_empty(), "failures": failures }))
    }
}

/// The `tools/list` entries for this module.
pub(super) fn tool_definitions() -> Vec<Value> {
    let workbook_id = json!({ "type": "string", "description": "Id of an open workbook." });
    let sheet =
        json!({ "type": "string", "description": "Sheet name. Defaults to the active sheet." });
    let tool = |name: &str,
                title: &str,
                description: &str,
                properties: Value,
                required: Value,
                read_only: bool| {
        json!({
            "name": name,
            "title": title,
            "description": description,
            "inputSchema": { "type": "object", "properties": properties, "required": required },
            "annotations": { "readOnlyHint": read_only, "destructiveHint": false, "openWorldHint": false }
        })
    };
    vec![
        tool(
            "inspect_workbook",
            "Inspect workbook",
            "Describe a workbook without reading every cell: each sheet's tables with their \
             range, header row, total row, and per column the header, type, fill-down formula \
             or a few sample values; plus defined names. Start here on a large workbook.",
            json!({ "workbook_id": workbook_id, "sheet": { "type": "string", "description": "Only this sheet." } }),
            json!(["workbook_id"]),
            true,
        ),
        tool(
            "trace_cell",
            "Trace cell",
            "What a cell's formula reads (precedents) and which formulas read the cell \
             (dependents), so the effect of changing it is known beforehand.",
            json!({
                "workbook_id": workbook_id,
                "cell": { "type": "string", "description": "e.g. \"B2\" or \"Sheet2!B2\"." },
                "sheet": sheet,
                "depth": { "type": "integer", "minimum": 1, "default": 3 }
            }),
            json!(["workbook_id", "cell"]),
            true,
        ),
        tool(
            "suggest_formula",
            "Suggest a formula",
            "Formulas that would continue the pattern around a cell, with confidence and the \
             cells they were copied from, plus a compact view of the headers and cells nearby \
             for writing one yourself. Nothing is written.",
            json!({
                "workbook_id": workbook_id,
                "cell": { "type": "string" },
                "sheet": sheet,
                "max_context_chars": { "type": "integer", "default": 2000 }
            }),
            json!(["workbook_id", "cell"]),
            true,
        ),
        tool(
            "audit_workbook",
            "Audit formulas",
            "Find likely formula mistakes: #REF!, a formula or typed number that breaks a \
             filled block, gaps, and totals that stop next to another number.",
            json!({ "workbook_id": workbook_id, "limit": { "type": "integer", "default": 100 } }),
            json!(["workbook_id"]),
            true,
        ),
        tool(
            "edit_structure",
            "Insert or delete rows or columns",
            "Insert or delete rows or columns, updating references as Excel does. Reports the \
             formulas rewritten, and refuses (unless allow_warnings) if a total would miss the \
             new rows, a reference would be lost or a range would shrink. Use dry_run to \
             preview.",
            json!({
                "workbook_id": workbook_id,
                "operation": { "type": "string", "enum": ["insert_rows", "delete_rows", "insert_columns", "delete_columns"] },
                "index": { "type": "integer", "minimum": 1, "description": "1-based first row or column." },
                "count": { "type": "integer", "minimum": 1, "default": 1 },
                "sheet": sheet,
                "dry_run": { "type": "boolean", "default": false },
                "allow_warnings": { "type": "boolean", "default": false }
            }),
            json!(["workbook_id", "operation", "index"]),
            false,
        ),
        tool(
            "verify_workbook",
            "Verify expectations",
            "Check the result of an edit: expected values or formulas, no error values \
             anywhere, and nothing changed since a checkpoint outside the ranges allowed.",
            json!({
                "workbook_id": workbook_id,
                "expect": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "cell": { "type": "string" },
                            "value": { "type": ["string", "number", "boolean", "null"] },
                            "formula": { "type": "string" }
                        },
                        "required": ["cell"]
                    }
                },
                "no_errors": { "type": "boolean", "default": false },
                "checkpoint": { "type": "string", "description": "Compare against this checkpoint." },
                "allowed_changes": { "type": "array", "items": { "type": "string" }, "description": "Ranges that may differ, e.g. \"Sheet1!A2:C9\"." }
            }),
            json!(["workbook_id"]),
            true,
        ),
    ]
}
