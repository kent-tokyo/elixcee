use elixcee::formula::MoveRect;
use elixcee::parser;
use elixcee::vm::{Variant, Vm};
use serde_json::{Map, Value, json};

use super::{Server, ToolResult, prop, sheet_and_range, target, tool, with_draft};
use crate::{
    MAX_COL, MAX_ROW, ToolError, opt_bool, opt_str, opt_u64, parse_cell, range_text, req_str,
    sheet_title, variant_to_json,
};

pub(super) fn definitions() -> Vec<Value> {
    let mut find = tool(
        "find_cells",
        "Find and replace",
        "Find cells containing a text (case-insensitive), in one sheet or all. Give replace to \
         change them; formulas are searched and changed only with in_formulas.",
        json!({
            "query": prop("string", "Text to look for."),
            "replace": prop("string", "Replacement text. Omit to only search."),
            "sheet": prop("string", "Sheet to search. Defaults to every sheet."),
            "exact": prop("boolean", "Match the whole cell."),
            "case_sensitive": prop("boolean", "Match case."),
            "in_formulas": prop("boolean", "Look at formula text instead of values."),
            "max_results": prop("integer", "Most matches listed (default 100)."),
        }),
        &["query"],
        false,
    );
    find["annotations"]["destructiveHint"] = json!(true);
    vec![
        tool(
            "edit_range",
            "Edit a range",
            "Clear, copy, move or sort a block of cells. Copy and move adjust formula \
             references as Excel does.",
            json!({
                "action": { "type": "string", "enum": ["clear", "copy", "move", "sort"] },
                "range": prop("string", "A1 range the action works on."),
                "to": prop("string", "Top-left destination cell for copy and move, e.g. \"F1\" or \"Sheet2!A1\"."),
                "what": { "type": "string", "enum": ["contents", "formats", "all"], "description": "What clear removes (default contents)." },
                "by": { "type": "array", "items": { "type": "object", "properties": { "column": { "type": "string" }, "descending": { "type": "boolean" } }, "required": ["column"] }, "description": "Sort keys, most important first." },
                "header": prop("boolean", "The range's first row is a header (sort)."),
            }),
            &["action", "range"],
            true,
        ),
        find,
    ]
}

/// A VBA `Sheets("..").Range("..")` for a sheet title and A1 range.
fn vba_range(title: &str, range: &str) -> String {
    format!(
        "Sheets(\"{}\").Range(\"{range}\")",
        title.replace('"', "\"\"")
    )
}

/// Run one VBA statement, for the operations VBA already defines exactly.
fn vba(vm: &mut Vm, statement: &str) -> Result<(), ToolError> {
    let code = format!("Sub ElixceeTool()\n{statement}\nEnd Sub\n");
    let program = parser::parse(&code).map_err(|e| format!("internal error: {e}"))?;
    vm.fail_on_unsupported = true;
    let result = vm.run_sub(&program, "ElixceeTool");
    vm.fail_on_unsupported = false;
    Ok(result?)
}

pub(super) fn edit_range(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let action = req_str(args, "action")?;
    with_draft(server, args, true, |vm| {
        let (key, bounds) = target(vm, args, "range")?;
        let ((r1, c1), (r2, c2)) = bounds;
        let title = sheet_title(vm, &key);
        let range = range_text(r1, c1, r2, c2);
        let mut out = json!({ "ok": true, "sheet": title, "range": range });
        match action {
            "clear" => {
                let method = match opt_str(args, "what")?.unwrap_or("contents") {
                    "contents" => "ClearContents",
                    "formats" => "ClearFormats",
                    "all" => "Clear",
                    other => return Err(format!("unknown what '{other}'").into()),
                };
                vba(vm, &format!("{}.{method}", vba_range(&title, &range)))?;
            }
            "copy" | "move" => {
                let to = req_str(args, "to")?;
                let (sheet, cell) = crate::split_sheet(Some(to), None);
                let dest_key = match sheet {
                    Some(name) => vm.resolve_sheet_key(Some(&name))?,
                    None => key.clone(),
                };
                let cell = cell.ok_or("to is required")?;
                let (dr, dc) =
                    parse_cell(&cell).ok_or_else(|| format!("'{cell}' is not a cell"))?;
                if dr + (r2 - r1) > MAX_ROW || dc + (c2 - c1) > MAX_COL {
                    return Err("the destination runs past the edge of the sheet".into());
                }
                let dest = range_text(dr, dc, dr + (r2 - r1), dc + (c2 - c1));
                if action == "copy" {
                    let dest_title = sheet_title(vm, &dest_key);
                    vba(
                        vm,
                        &format!(
                            "{}.Copy {}",
                            vba_range(&title, &range),
                            vba_range(&dest_title, &range_text(dr, dc, dr, dc))
                        ),
                    )?;
                } else if dest_key == key {
                    vm.move_range_on_sheet(&key, MoveRect { r1, c1, r2, c2 }, dr, dc)?;
                } else {
                    return Err("move works within one sheet; use copy then clear".into());
                }
                out["destination"] = json!(dest);
            }
            "sort" => {
                let Some(Value::Array(by)) = args.get("by") else {
                    return Err("sort needs by, e.g. [{\"column\": \"B\"}]".into());
                };
                if by.is_empty() || by.len() > 8 {
                    return Err("give 1 to 8 sort keys".into());
                }
                let header = opt_bool(args, "header")?.unwrap_or(false);
                // Stable sorts applied from the least important key upwards.
                for entry in by.iter().rev() {
                    let entry = entry.as_object().ok_or("each sort key is an object")?;
                    let column = req_str(entry, "column")?;
                    let col = parse_cell(&format!("{column}1"))
                        .map(|(_, c)| c)
                        .filter(|c| (c1..=c2).contains(c))
                        .ok_or_else(|| format!("sort column '{column}' is not in {range}"))?;
                    let descending = opt_bool(entry, "descending")?.unwrap_or(false);
                    vm.sort_range_on_sheet(&key, r1, c1, r2, c2, col, descending, header);
                }
            }
            other => return Err(format!("unknown action '{other}'").into()),
        }
        Ok(out)
    })
}

fn text_of(value: &Variant) -> Option<String> {
    match variant_to_json(value) {
        Value::Null => None,
        Value::String(s) => Some(s),
        other => Some(other.to_string()),
    }
}

/// `text` with every match of `query` replaced, or `None` without a match.
fn replaced(text: &str, query: &str, with: &str, exact: bool, case: bool) -> Option<String> {
    let fold = |s: &str| {
        if case {
            s.to_string()
        } else {
            s.to_lowercase()
        }
    };
    let needle = fold(query);
    if exact {
        return (fold(text) == needle).then(|| with.to_string());
    }
    let mut out = String::new();
    let mut rest = text;
    let mut found = false;
    'outer: while !rest.is_empty() {
        for (at, _) in rest.char_indices() {
            // Take as many characters as the query has and compare folded.
            let end = rest[at..]
                .char_indices()
                .nth(query.chars().count())
                .map_or(rest.len(), |(n, _)| at + n);
            if fold(&rest[at..end]) == needle {
                out.push_str(&rest[..at]);
                out.push_str(with);
                rest = &rest[end..];
                found = true;
                continue 'outer;
            }
        }
        break;
    }
    out.push_str(rest);
    found.then_some(out)
}

pub(super) fn find_cells(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let query = req_str(args, "query")?.to_string();
    if query.is_empty() {
        return Err("query is empty".into());
    }
    let replace = opt_str(args, "replace")?.map(str::to_string);
    let exact = opt_bool(args, "exact")?.unwrap_or(false);
    let case = opt_bool(args, "case_sensitive")?.unwrap_or(false);
    let in_formulas = opt_bool(args, "in_formulas")?.unwrap_or(false);
    let limit = opt_u64(args, "max_results")?.unwrap_or(100).min(1_000) as usize;
    let external = server.config.allow_external_formulas;

    with_draft(server, args, replace.is_some(), |vm| {
        let keys: Vec<String> = match opt_str(args, "sheet")? {
            Some(_) => vec![sheet_and_range(vm, args, "sheet_range")?.0],
            None => vm.sheet_titles().iter().map(|t| t.to_lowercase()).collect(),
        };
        let mut matches = Vec::new();
        let mut total = 0usize;
        let mut writes = Vec::new();
        for key in &keys {
            let Some(cells) = vm.get_sheet_cells(key) else {
                continue;
            };
            let mut found: Vec<((u32, u32), String, Option<String>)> = cells
                .iter()
                .filter_map(|(&pos, cell)| {
                    let text = if in_formulas {
                        cell.formula.clone()?
                    } else {
                        text_of(&cell.value)?
                    };
                    let new =
                        replaced(&text, &query, replace.as_deref().unwrap_or(""), exact, case)?;
                    // A formula's value is never replaced by text.
                    let new = (replace.is_some() && (in_formulas || cell.formula.is_none()))
                        .then_some(new);
                    Some((pos, text, new))
                })
                .collect();
            found.sort_unstable_by_key(|f| f.0);
            let title = sheet_title(vm, key);
            for ((row, col), text, new) in found {
                total += 1;
                if matches.len() < limit {
                    matches.push(json!({
                        "sheet": title,
                        "cell": range_text(row, col, row, col),
                        "text": text,
                    }));
                }
                if let Some(new) = new {
                    writes.push((key.clone(), row, col, new));
                }
            }
        }
        let replaced_count = writes.len();
        let active = vm.active_sheet.clone();
        for (key, row, col, new) in writes {
            vm.active_sheet = key;
            if in_formulas || new.starts_with('=') {
                super::guard::check(&new, external)?;
            }
            if in_formulas {
                vm.set_cell_formula(row, col, &new)?;
            } else {
                let value = match new.parse::<f64>() {
                    Ok(n) if n.is_finite() => Variant::Float(n),
                    _ => Variant::Str(new.into()),
                };
                vm.set_cell_value(row, col, value)?;
            }
        }
        vm.active_sheet = active;
        Ok(json!({
            "ok": true,
            "total": total,
            "replaced": replaced_count,
            "matches": matches,
        }))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn replaces_text() {
        assert_eq!(
            replaced("Abc abc", "ABC", "x", false, false).as_deref(),
            Some("x x")
        );
        assert_eq!(
            replaced("Abc abc", "abc", "x", false, true).as_deref(),
            Some("Abc x")
        );
        assert_eq!(
            replaced("あいうあ", "あ", "x", false, false).as_deref(),
            Some("xいうx")
        );
        assert_eq!(replaced("abc", "ab", "x", true, false), None);
        assert_eq!(replaced("abc", "z", "x", false, false), None);
    }
}
