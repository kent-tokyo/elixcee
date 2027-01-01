use elixcee::reader::{ConditionalFormatStyle, DataValidationSpec};
use elixcee::vm::{
    CommentSpec, ConditionalFormatKind, ConditionalFormatRule, HyperlinkSpec, HyperlinkTarget,
    MergeRect,
};
use serde_json::{Map, Value, json};

use super::{
    Server, ToolResult, opt_color, opt_number, opt_object, prop, target, tool, with_draft,
};
use crate::{ToolError, opt_bool, opt_str, parse_cell, range_text, req_str, split_sheet};

pub(super) fn definitions() -> Vec<Value> {
    vec![
        tool(
            "add_rule",
            "Add validation or conditional format",
            "Add a data validation rule (drop-down lists, number limits) or a conditional \
             format to a range.",
            json!({
                "range": prop("string", "A1 range the rule covers."),
                "kind": { "type": "string", "enum": ["validation", "conditional_format"] },
                "validation": prop("object", "{type: list|whole|decimal|date|time|textLength|custom, operator: between|notBetween|equal|notEqual|greaterThan|lessThan|greaterThanOrEqual|lessThanOrEqual, formula1, formula2, allow_blank, prompt, error}. A list is formula1 \"\\\"A,B,C\\\"\" or a range like \"$A$1:$A$3\"."),
                "format": prop("object", "{rule: cell_is|formula|contains_text|duplicates|unique|top|bottom|above_average|below_average|color_scale|data_bar, operator, formula1, formula2, text, rank, percent, colors: [..], color, bold, italic, underline, font_color, fill_color, stop_if_true}"),
            }),
            &["range", "kind"],
            false,
        ),
        tool(
            "set_table",
            "Create a table",
            "Turn a range with a header row into an Excel table.",
            json!({
                "range": prop("string", "A1 range including the header row."),
                "name": prop("string", "Table name, unique in the workbook."),
                "style": prop("string", "Table style, e.g. \"TableStyleMedium2\"."),
            }),
            &["range", "name"],
            false,
        ),
        tool(
            "set_name",
            "Define a name",
            "Add or remove a defined name such as Sales = Sheet1!$A$1:$A$10.",
            json!({
                "name": prop("string", "The name."),
                "refers_to": prop("string", "Formula or range it stands for. Omit to remove the name."),
                "sheet": prop("string", "Make the name local to this sheet. Defaults to workbook-wide."),
            }),
            &["name"],
            true,
        ),
        tool(
            "set_note",
            "Comment or hyperlink",
            "Set or remove a cell's comment and hyperlink.",
            json!({
                "cell": prop("string", "Cell such as \"B2\"."),
                "comment": prop("string", "Comment text; \"\" removes it."),
                "author": prop("string", "Comment author."),
                "url": prop("string", "Link target; \"\" removes the link."),
                "location": prop("string", "Link to a place in the workbook, e.g. \"Sheet2!A1\"."),
                "tooltip": prop("string", "Link tooltip."),
            }),
            &["cell"],
            false,
        ),
    ]
}

fn strip_eq(text: &str) -> String {
    text.strip_prefix('=').unwrap_or(text).to_string()
}

fn validation(map: &Map<String, Value>) -> Result<DataValidationSpec, ToolError> {
    let kind = req_str(map, "type")?;
    if ![
        "list",
        "whole",
        "decimal",
        "date",
        "time",
        "textLength",
        "custom",
    ]
    .contains(&kind)
    {
        return Err(format!("unknown validation type '{kind}'").into());
    }
    let prompt = opt_str(map, "prompt")?.map(str::to_string);
    let error = opt_str(map, "error")?.map(str::to_string);
    Ok(DataValidationSpec {
        validation_type: kind.to_string(),
        operator: opt_str(map, "operator")?.map(str::to_string),
        formula1: opt_str(map, "formula1")?.map(strip_eq),
        formula2: opt_str(map, "formula2")?.map(strip_eq),
        allow_blank: opt_bool(map, "allow_blank")?.unwrap_or(true),
        show_input_message: prompt.is_some(),
        prompt_title: None,
        prompt,
        show_error_message: true,
        error_style: None,
        error_title: None,
        error,
    })
}

fn conditional(
    map: &Map<String, Value>,
    area: MergeRect,
) -> Result<ConditionalFormatRule, ToolError> {
    let formula =
        |key: &str| -> Result<Option<String>, ToolError> { Ok(opt_str(map, key)?.map(strip_eq)) };
    let need = |key: &str| -> Result<String, ToolError> {
        formula(key)?.ok_or_else(|| format!("format.{key} is required").into())
    };
    let rule = req_str(map, "rule")?;
    let rank = opt_number(map, "rank")?.map_or(10, |n| n.clamp(1.0, 1000.0) as u32);
    let percent = opt_bool(map, "percent")?.unwrap_or(false);
    let kind = match rule {
        "cell_is" => ConditionalFormatKind::CellIs {
            operator: opt_str(map, "operator")?.unwrap_or("equal").to_string(),
            formula1: need("formula1")?,
            formula2: formula("formula2")?,
        },
        "formula" => ConditionalFormatKind::Expression {
            formula: need("formula1")?,
        },
        "contains_text" => ConditionalFormatKind::Text {
            rule_type: "containsText".to_string(),
            text: req_str(map, "text")?.to_string(),
        },
        "duplicates" => ConditionalFormatKind::DuplicateValues,
        "unique" => ConditionalFormatKind::UniqueValues,
        "top" | "bottom" => ConditionalFormatKind::Top10 {
            rank,
            percent,
            bottom: rule == "bottom",
        },
        "above_average" | "below_average" => ConditionalFormatKind::AboveAverage {
            above: rule == "above_average",
            equal: false,
        },
        "color_scale" => {
            let colors = crate::opt_str_list(map, "colors")?;
            if !(2..=3).contains(&colors.len()) {
                return Err("color_scale needs 2 or 3 colors".into());
            }
            ConditionalFormatKind::ColorScale {
                colors: colors
                    .iter()
                    .map(|c| super::argb(c))
                    .collect::<Result<_, _>>()?,
            }
        }
        "data_bar" => ConditionalFormatKind::DataBar {
            color: opt_color(map, "color")?.unwrap_or_else(|| "FF638EC6".to_string()),
        },
        other => return Err(format!("unknown format rule '{other}'").into()),
    };
    let style = ConditionalFormatStyle {
        bold: opt_bool(map, "bold")?.unwrap_or(false),
        italic: opt_bool(map, "italic")?.unwrap_or(false),
        underline: opt_bool(map, "underline")?.unwrap_or(false),
        font_color: opt_color(map, "font_color")?,
        fill_color: opt_color(map, "fill_color")?,
    };
    let scale = matches!(
        kind,
        ConditionalFormatKind::ColorScale { .. } | ConditionalFormatKind::DataBar { .. }
    );
    Ok(ConditionalFormatRule {
        sqref: vec![area],
        kind,
        style: (!scale && style != ConditionalFormatStyle::default()).then_some(style),
        stop_if_true: opt_bool(map, "stop_if_true")?.unwrap_or(false),
    })
}

pub(super) fn add_rule(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let kind = req_str(args, "kind")?;
    for field in ["validation", "format"] {
        if let Some(map) = opt_object(args, field)? {
            for formula in ["formula1", "formula2"] {
                if let Some(text) = opt_str(map, formula)? {
                    super::guard::check(text, server.config.allow_external_formulas)?;
                }
            }
        }
    }
    with_draft(server, args, false, |vm| {
        let (key, bounds) = target(vm, args, "range")?;
        let ((r1, c1), (r2, c2)) = bounds;
        match kind {
            "validation" => {
                let map = opt_object(args, "validation")?.ok_or("validation is required")?;
                vm.add_data_validation_on_sheet(&key, vec![bounds], validation(map)?);
            }
            "conditional_format" => {
                let map = opt_object(args, "format")?.ok_or("format is required")?;
                vm.add_conditional_format_on_sheet(&key, conditional(map, bounds)?);
            }
            other => return Err(format!("unknown kind '{other}'").into()),
        }
        Ok(json!({ "ok": true, "range": range_text(r1, c1, r2, c2) }))
    })
}

pub(super) fn set_table(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let name = req_str(args, "name")?;
    let style = opt_str(args, "style")?;
    with_draft(server, args, false, |vm| {
        let (key, bounds) = target(vm, args, "range")?;
        let ((r1, c1), (r2, c2)) = bounds;
        vm.create_table_on_sheet(&key, bounds, Some(name), Some(name), style)?;
        Ok(json!({ "ok": true, "name": name, "range": range_text(r1, c1, r2, c2) }))
    })
}

pub(super) fn set_name(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let name = req_str(args, "name")?;
    let refers_to = opt_str(args, "refers_to")?;
    let sheet = opt_str(args, "sheet")?;
    if let Some(refers_to) = refers_to {
        super::guard::check(refers_to, server.config.allow_external_formulas)?;
    }
    with_draft(server, args, true, |vm| {
        match refers_to {
            Some(refers_to) => vm.set_defined_name(name, sheet, refers_to)?,
            None => {
                if !vm.remove_defined_name(name, sheet)? {
                    return Err(format!("no defined name '{name}'").into());
                }
            }
        }
        Ok(json!({ "ok": true, "name": name, "removed": refers_to.is_none() }))
    })
}

pub(super) fn set_note(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let comment = opt_str(args, "comment")?;
    let url = opt_str(args, "url")?;
    let location = opt_str(args, "location")?;
    if comment.is_none() && url.is_none() && location.is_none() {
        return Err("give comment, url or location".into());
    }
    with_draft(server, args, false, |vm| {
        let (sheet, cell) = split_sheet(Some(req_str(args, "cell")?), opt_str(args, "sheet")?);
        let key = vm.resolve_sheet_key(sheet.as_deref())?;
        let cell = cell.ok_or("cell is required")?;
        let (row, col) = parse_cell(&cell).ok_or_else(|| format!("'{cell}' is not a cell"))?;
        if let Some(text) = comment {
            let note = (!text.is_empty()).then(|| CommentSpec {
                text: text.to_string(),
                author: opt_str(args, "author")
                    .ok()
                    .flatten()
                    .unwrap_or("elixcee")
                    .to_string(),
            });
            vm.set_comment_on_sheet(&key, row, col, note);
        }
        if url.is_some() || location.is_some() {
            let target = match (url, location) {
                (Some(url), None) if !url.is_empty() => {
                    let lower = url.to_ascii_lowercase();
                    if !["http://", "https://", "mailto:"]
                        .iter()
                        .any(|p| lower.starts_with(p))
                    {
                        return Err("url must start with http://, https:// or mailto:".into());
                    }
                    Some(HyperlinkTarget::Url(url.to_string()))
                }
                (None, Some(location)) if !location.is_empty() => {
                    Some(HyperlinkTarget::Location(location.to_string()))
                }
                (Some(""), None) | (None, Some("")) => None,
                _ => return Err("give either url or location".into()),
            };
            let tooltip = opt_str(args, "tooltip")?.map(str::to_string);
            let link = target.map(|target| HyperlinkSpec {
                target,
                tooltip,
                display: None,
            });
            vm.set_hyperlink_on_sheet(&key, row, col, link);
        }
        Ok(json!({ "ok": true, "cell": range_text(row, col, row, col) }))
    })
}
