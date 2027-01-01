use elixcee::vm::protection::{SheetProtectionSpec, legacy_password_hash};
use elixcee::vm::{SheetState, Variant};
use serde_json::{Map, Value, json};

use super::{
    Server, ToolResult, argb, opt_number, opt_object, prop, sheet_and_range, tool, with_draft,
};
use crate::{MAX_COL, MAX_ROW, opt_bool, opt_str, parse_cell, parse_range, req_str};

pub(super) fn definitions() -> Vec<Value> {
    vec![
        tool(
            "manage_sheets",
            "Manage sheets",
            "Add, rename, copy, delete, move, hide or show a sheet, or set its tab color.",
            json!({
                "action": { "type": "string", "enum": ["add", "rename", "copy", "delete", "move", "hide", "show", "tab_color"] },
                "sheet": prop("string", "Sheet to act on (for add: the new name)."),
                "new_name": prop("string", "New name for rename or copy."),
                "index": prop("integer", "0-based tab position for add or move."),
                "color": prop("string", "Tab color like #FF0000; omit to remove."),
            }),
            &["action", "sheet"],
            true,
        ),
        tool(
            "set_sheet_layout",
            "Set sheet layout",
            "Set column widths, row heights, hidden rows and columns, frozen panes, autofilter, \
             view options, page setup and protection of a sheet. Only the given settings change.",
            json!({
                "column_widths": prop("object", "Width in characters by column range, e.g. {\"A\": 20, \"C:E\": 8.5}."),
                "row_heights": prop("object", "Height in points by row range, e.g. {\"1\": 24, \"2:10\": 18}."),
                "hide_columns": prop("string", "Columns to hide, e.g. \"C:E\"."),
                "show_columns": prop("string", "Columns to unhide."),
                "hide_rows": prop("string", "Rows to hide, e.g. \"2:5\"."),
                "show_rows": prop("string", "Rows to unhide."),
                "freeze": prop("string", "Top-left cell of the scrollable pane, e.g. \"B2\"; \"none\" unfreezes."),
                "autofilter": prop("string", "Range with a header row, e.g. \"A1:D100\"; \"none\" removes it."),
                "view": prop("object", "zoom, show_grid_lines, show_headers, show_zeros, right_to_left."),
                "page_setup": prop("object", "orientation, papersize, zoom, fittopageswide, fittopagestall, leftmargin, ... (VBA PageSetup names)."),
                "protect": prop("object", "{\"password\": \"...\", \"allow\": [\"sort\", \"format_cells\"]} protects the sheet; {} protects without a password."),
                "unprotect": prop("boolean", "Remove sheet protection."),
            }),
            &[],
            false,
        ),
    ]
}

pub(super) fn manage_sheets(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let action = req_str(args, "action")?;
    let sheet = req_str(args, "sheet")?;
    let new_name = opt_str(args, "new_name")?;
    let index = opt_number(args, "index")?.map(|n| n.max(0.0) as usize);
    let color = opt_str(args, "color")?.map(argb).transpose()?;
    with_draft(server, args, true, |vm| {
        let need_new = || {
            new_name
                .filter(|n| !n.trim().is_empty())
                .ok_or_else(|| crate::ToolError::from("new_name is required"))
        };
        match action {
            "add" => {
                if sheet.trim().is_empty() {
                    return Err("the new sheet needs a name".into());
                }
                if vm.resolve_sheet_key(Some(sheet)).is_ok() {
                    return Err(format!("sheet '{sheet}' already exists").into());
                }
                vm.ensure_sheet_at(sheet, index);
            }
            "rename" => vm.rename_sheet(sheet, need_new()?)?,
            "copy" => vm.copy_sheet(sheet, need_new()?)?,
            "delete" => vm.delete_sheet(sheet)?,
            "move" => vm.move_sheet(sheet, index.ok_or("index is required")?)?,
            "hide" => vm.set_sheet_state(sheet, SheetState::Hidden)?,
            "show" => vm.set_sheet_state(sheet, SheetState::Visible)?,
            "tab_color" => {
                let key = vm.resolve_sheet_key(Some(sheet))?;
                vm.set_tab_color_on_sheet(&key, color.as_deref())?;
            }
            other => return Err(format!("unknown action '{other}'").into()),
        }
        Ok(json!({ "ok": true, "sheets": vm.sheet_titles() }))
    })
}

/// `"C"`, `"C:E"` as 1-based column numbers.
fn columns(text: &str) -> Result<(u32, u32), crate::ToolError> {
    let (a, b) = text.split_once(':').unwrap_or((text, text));
    let number = |t: &str| {
        parse_cell(&format!("{}1", t.trim()))
            .map(|(_, col)| col)
            .filter(|&c| c <= MAX_COL)
            .ok_or_else(|| {
                crate::ToolError::from(format!("'{text}' is not a column range like C:E"))
            })
    };
    let (a, b) = (number(a)?, number(b)?);
    Ok((a.min(b), a.max(b)))
}

/// `"3"`, `"2:5"` as row numbers.
fn rows(text: &str) -> Result<(u32, u32), crate::ToolError> {
    let (a, b) = text.split_once(':').unwrap_or((text, text));
    let number = |t: &str| {
        t.trim()
            .parse::<u32>()
            .ok()
            .filter(|r| (1..=MAX_ROW).contains(r))
            .ok_or_else(|| crate::ToolError::from(format!("'{text}' is not a row range like 2:5")))
    };
    let (a, b) = (number(a)?, number(b)?);
    Ok((a.min(b), a.max(b)))
}

/// Rows hidden or sized one call may name.
const MAX_ROW_SPAN: u32 = 100_000;

fn variant(value: &Value) -> Result<Variant, crate::ToolError> {
    Ok(match value {
        Value::Bool(b) => Variant::Boolean(*b),
        Value::Number(n) => match n.as_i64() {
            Some(i) => Variant::Integer(i),
            None => Variant::Float(n.as_f64().ok_or("number out of range")?),
        },
        Value::String(s) => Variant::Str(s.clone().into()),
        _ => return Err("settings must be strings, numbers or booleans".into()),
    })
}

pub(super) fn set_sheet_layout(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    with_draft(server, args, false, |vm| {
        let (key, _) = sheet_and_range(vm, args, "sheet_range")?;
        let mut changed = Vec::new();
        if let Some(map) = opt_object(args, "column_widths")? {
            for (range, width) in map {
                let (a, b) = columns(range)?;
                let width = width.as_f64().ok_or("column widths must be numbers")?;
                if !(0.0..=255.0).contains(&width) {
                    return Err("column widths must be 0 to 255".into());
                }
                vm.set_column_width_on_sheet(&key, a, b, Some(width));
            }
            changed.push("column_widths");
        }
        if let Some(map) = opt_object(args, "row_heights")? {
            for (range, height) in map {
                let (a, b) = rows(range)?;
                let height = height.as_f64().ok_or("row heights must be numbers")?;
                if !(0.0..=409.0).contains(&height) {
                    return Err("row heights must be 0 to 409".into());
                }
                if b - a >= MAX_ROW_SPAN {
                    return Err("too many rows at once".into());
                }
                for row in a..=b {
                    vm.set_row_height_on_sheet(&key, row, Some(height));
                }
            }
            changed.push("row_heights");
        }
        for (name, hidden) in [("hide_columns", true), ("show_columns", false)] {
            if let Some(text) = opt_str(args, name)? {
                let (a, b) = columns(text)?;
                for col in a..=b {
                    vm.set_column_hidden_on_sheet(&key, col, hidden);
                }
                changed.push(name);
            }
        }
        for (name, hidden) in [("hide_rows", true), ("show_rows", false)] {
            if let Some(text) = opt_str(args, name)? {
                let (a, b) = rows(text)?;
                if b - a >= MAX_ROW_SPAN {
                    return Err("too many rows at once".into());
                }
                for row in a..=b {
                    vm.set_row_hidden_on_sheet(&key, row, hidden);
                }
                changed.push(name);
            }
        }
        if let Some(text) = opt_str(args, "freeze")? {
            let cell = if text.eq_ignore_ascii_case("none") {
                None
            } else {
                Some(parse_cell(text).ok_or_else(|| format!("'{text}' is not a cell"))?)
            };
            vm.set_freeze_panes_on_sheet(&key, cell);
            changed.push("freeze");
        }
        if let Some(text) = opt_str(args, "autofilter")? {
            if text.eq_ignore_ascii_case("none") {
                vm.remove_autofilter_on_sheet(&key);
            } else {
                vm.add_autofilter_on_sheet(&key, parse_range(text)?);
            }
            changed.push("autofilter");
        }
        if let Some(map) = opt_object(args, "view")? {
            for (name, value) in map {
                vm.set_sheet_view_option(&key, name, &variant(value)?)?;
            }
            changed.push("view");
        }
        if let Some(map) = opt_object(args, "page_setup")? {
            for (name, value) in map {
                vm.set_page_setup_property(&key, name, &variant(value)?)?;
            }
            changed.push("page_setup");
        }
        if opt_bool(args, "unprotect")? == Some(true) {
            vm.set_sheet_protection(&key, None)?;
            changed.push("unprotect");
        }
        if let Some(map) = opt_object(args, "protect")? {
            let password_hash = opt_str(map, "password")?.map(legacy_password_hash);
            let allow = crate::opt_str_list(map, "allow")?;
            vm.set_sheet_protection(
                &key,
                Some(SheetProtectionSpec {
                    password_hash,
                    allow,
                }),
            )?;
            changed.push("protect");
        }
        if changed.is_empty() {
            return Err("nothing to change: give at least one layout setting".into());
        }
        Ok(json!({ "ok": true, "changed": changed }))
    })
}
