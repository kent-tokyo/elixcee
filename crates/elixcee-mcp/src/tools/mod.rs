//! Workbook editing tools: sheets, formatting, layout, ranges, search,
//! rules, tables, names and notes. Each works on a fork of the workbook and
//! replaces it only when every step succeeds.

mod analyze;
mod edit;
mod format;
pub(crate) mod guard;
mod media;
pub(crate) mod pivot;
mod rules;
mod sheets;

use std::time::{Duration, Instant};

use elixcee::vm::Vm;
use serde_json::{Map, Value, json};

use super::{Server, ToolError, ToolResult, opt_str, parse_range, split_sheet};

/// Tool definitions, appended to the server's own list.
pub(super) fn definitions() -> Vec<Value> {
    let mut tools = sheets::definitions();
    tools.extend(format::definitions());
    tools.extend(edit::definitions());
    tools.extend(rules::definitions());
    tools.extend(media::definitions());
    tools.extend(analyze::definitions());
    tools.extend(pivot::definitions());
    tools
}

/// Run `name` if it is one of these tools.
pub(super) fn call(
    server: &mut Server,
    name: &str,
    args: &Map<String, Value>,
) -> Option<ToolResult> {
    Some(match name {
        "manage_sheets" => sheets::manage_sheets(server, args),
        "set_sheet_layout" => sheets::set_sheet_layout(server, args),
        "format_range" => format::format_range(server, args),
        "edit_range" => edit::edit_range(server, args),
        "find_cells" => edit::find_cells(server, args),
        "add_rule" => rules::add_rule(server, args),
        "set_table" => rules::set_table(server, args),
        "set_name" => rules::set_name(server, args),
        "set_note" => rules::set_note(server, args),
        "add_chart" => media::add_chart(server, args),
        "insert_image" => media::insert_image(server, args),
        "read_images" => media::read_images(server, args),
        "read_vba" => media::read_vba(server, args),
        "summarize_range" => analyze::summarize_range(server, args),
        "goal_seek" => analyze::goal_seek(server, args),
        "create_pivot_table" => pivot::create_pivot_table(server, args),
        "add_sparklines" => pivot::add_sparklines(server, args),
        _ => return None,
    })
}

/// A JSON Schema property of the given type.
fn prop(kind: &str, description: &str) -> Value {
    json!({ "type": kind, "description": description })
}

/// A tool definition taking `workbook_id` and `sheet` besides `properties`.
fn tool(
    name: &str,
    title: &str,
    description: &str,
    mut properties: Value,
    required: &[&str],
    destructive: bool,
) -> Value {
    properties["workbook_id"] = prop("string", "Id returned by open_workbook or create_workbook.");
    if properties.get("sheet").is_none() {
        properties["sheet"] = prop("string", "Sheet name. Defaults to the active sheet.");
    }
    let mut required: Vec<&str> = required.to_vec();
    required.insert(0, "workbook_id");
    json!({
        "name": name,
        "title": title,
        "description": description,
        "inputSchema": { "type": "object", "properties": properties, "required": required },
        "annotations": { "readOnlyHint": false, "destructiveHint": destructive, "openWorldHint": false }
    })
}

/// Apply `edit` to a copy of the workbook; keep it only if it succeeds.
fn with_draft(
    server: &mut Server,
    args: &Map<String, Value>,
    recalculate: bool,
    edit: impl FnOnce(&mut Vm) -> ToolResult,
) -> ToolResult {
    let timeout = Duration::from_millis(server.config.default_timeout_ms);
    let workbook = server.workbook_mut(args)?;
    let mut draft = workbook.vm.fork();
    draft.deadline = Some(Instant::now() + timeout);
    let out = edit(&mut draft)?;
    if recalculate {
        draft
            .recalculate_all_with_spills()
            .map_err(|e| format!("recalculation failed: {e}"))?;
    }
    draft.deadline = None;
    workbook.vm = draft;
    Ok(out)
}

/// The sheet key a `range`/`sheet` argument pair names, and the range part.
fn sheet_and_range(
    vm: &Vm,
    args: &Map<String, Value>,
    field: &str,
) -> Result<(String, Option<String>), ToolError> {
    let (sheet, range) = split_sheet(opt_str(args, field)?, opt_str(args, "sheet")?);
    Ok((vm.resolve_sheet_key(sheet.as_deref())?, range))
}

/// Like `sheet_and_range`, with the range required and parsed.
fn target(
    vm: &Vm,
    args: &Map<String, Value>,
    field: &str,
) -> Result<(String, super::Bounds), ToolError> {
    let (key, range) = sheet_and_range(vm, args, field)?;
    let range = range.ok_or_else(|| format!("{field} is required"))?;
    Ok((key, parse_range(&range)?))
}

/// The most cells one styling or rule call may touch.
fn check_size(server_max: usize, ((r1, c1), (r2, c2)): super::Bounds) -> Result<(), ToolError> {
    let cells = (r2 - r1 + 1) as usize * (c2 - c1 + 1) as usize;
    if cells > server_max {
        return Err(
            format!("the range has {cells} cells; the limit is {server_max} per call").into(),
        );
    }
    Ok(())
}

/// `#RRGGBB`, `RRGGBB` or `AARRGGBB` as `AARRGGBB`.
fn argb(text: &str) -> Result<String, ToolError> {
    let hex = text.strip_prefix('#').unwrap_or(text).to_ascii_uppercase();
    if !hex.chars().all(|c| c.is_ascii_hexdigit()) {
        return Err(format!("'{text}' is not a color like #FF0000").into());
    }
    match hex.len() {
        6 => Ok(format!("FF{hex}")),
        8 => Ok(hex),
        _ => Err(format!("'{text}' is not a color like #FF0000").into()),
    }
}

fn opt_color(args: &Map<String, Value>, key: &str) -> Result<Option<String>, ToolError> {
    opt_str(args, key)?.map(argb).transpose()
}

fn opt_number(args: &Map<String, Value>, key: &str) -> Result<Option<f64>, ToolError> {
    match args.get(key) {
        None | Some(Value::Null) => Ok(None),
        Some(v) => v
            .as_f64()
            .map(Some)
            .ok_or_else(|| format!("{key} must be a number").into()),
    }
}

fn opt_object<'a>(
    args: &'a Map<String, Value>,
    key: &str,
) -> Result<Option<&'a Map<String, Value>>, ToolError> {
    match args.get(key) {
        None | Some(Value::Null) => Ok(None),
        Some(Value::Object(map)) => Ok(Some(map)),
        Some(_) => Err(format!("{key} must be an object").into()),
    }
}

/// The VBA of the workbook file's modules, for `run_vba` without
/// `code`.
pub(super) fn stored_vba(server: &Server, args: &Map<String, Value>) -> Result<String, ToolError> {
    media::stored_vba(server, args)
}
