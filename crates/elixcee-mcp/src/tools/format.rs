use elixcee::reader::{AlignmentEdit, BorderEdit, BorderSideEdit, FontEdit, ProtectionEdit};
use elixcee::vm::{FillEdit, StyleAttrEdit};
use serde_json::{Map, Value, json};

use super::{
    Server, ToolResult, argb, check_size, opt_color, opt_number, opt_object, prop, target, tool,
    with_draft,
};
use crate::{ToolError, opt_bool, opt_str, range_text};

pub(super) fn definitions() -> Vec<Value> {
    vec![tool(
        "format_range",
        "Format cells",
        "Set fonts, fill color, borders, alignment, number format, cell protection, and merge \
         or unmerge cells. Only the given settings change.",
        json!({
            "range": prop("string", "A1 range such as \"A1:D1\" or \"Sheet2!B2\"."),
            "font": prop("object", "{bold, italic, underline, strike: boolean, size: number, color: \"#RRGGBB\", name: string}"),
            "fill": prop("string", "Solid fill color like \"#FFFF00\", or \"none\" to clear."),
            "border": prop("object", "{left, right, top, bottom, diagonal: {style: \"thin\"|\"medium\"|\"thick\"|\"double\"|\"dashed\", color: \"#000000\"}}; \"all\" sets the four outer sides."),
            "alignment": prop("object", "{horizontal: \"left\"|\"center\"|\"right\", vertical: \"top\"|\"center\"|\"bottom\", wrap_text: boolean, indent: integer}"),
            "number_format": prop("string", "Excel format code, e.g. \"#,##0.00\", \"0%\", \"yyyy-mm-dd\"."),
            "locked": prop("boolean", "Cell locked flag (matters when the sheet is protected)."),
            "hidden_formula": prop("boolean", "Hide the formula when the sheet is protected."),
            "merge": prop("boolean", "true merges the range, false unmerges it."),
        }),
        &["range"],
        false,
    )]
}

fn font(map: &Map<String, Value>) -> Result<FontEdit, ToolError> {
    Ok(FontEdit {
        bold: opt_bool(map, "bold")?,
        italic: opt_bool(map, "italic")?,
        underline: opt_bool(map, "underline")?,
        strike: opt_bool(map, "strike")?,
        size: opt_number(map, "size")?,
        color_argb: opt_color(map, "color")?,
        name: opt_str(map, "name")?.map(str::to_string),
    })
}

fn side(map: &Map<String, Value>) -> Result<BorderSideEdit, ToolError> {
    Ok(BorderSideEdit {
        style: opt_str(map, "style")?
            .map(str::to_string)
            .or(Some("thin".into())),
        color_argb: opt_color(map, "color")?,
    })
}

fn border(map: &Map<String, Value>) -> Result<BorderEdit, ToolError> {
    let all = opt_object(map, "all")?.map(side).transpose()?;
    let pick = |name: &str| -> Result<Option<BorderSideEdit>, ToolError> {
        Ok(opt_object(map, name)?
            .map(side)
            .transpose()?
            .or_else(|| all.clone()))
    };
    Ok(BorderEdit {
        left: pick("left")?,
        right: pick("right")?,
        top: pick("top")?,
        bottom: pick("bottom")?,
        diagonal: opt_object(map, "diagonal")?.map(side).transpose()?,
    })
}

pub(super) fn format_range(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let max_cells = server.config.max_cells;
    with_draft(server, args, false, |vm| {
        let (key, bounds) = target(vm, args, "range")?;
        check_size(max_cells, bounds)?;
        let ((r1, c1), (r2, c2)) = bounds;
        let mut applied = Vec::new();

        let mut edit = StyleAttrEdit::default();
        if let Some(map) = opt_object(args, "font")? {
            edit.font = Some(font(map)?);
            applied.push("font");
        }
        if let Some(text) = opt_str(args, "fill")? {
            edit.fill = Some(FillEdit {
                color_argb: if text.eq_ignore_ascii_case("none") {
                    "none".to_string()
                } else {
                    argb(text)?
                },
            });
            applied.push("fill");
        }
        if let Some(map) = opt_object(args, "border")? {
            edit.border = Some(border(map)?);
            applied.push("border");
        }
        if let Some(map) = opt_object(args, "alignment")? {
            edit.alignment = Some(AlignmentEdit {
                horizontal: opt_str(map, "horizontal")?.map(str::to_string),
                vertical: opt_str(map, "vertical")?.map(str::to_string),
                wrap_text: opt_bool(map, "wrap_text")?,
                indent: opt_number(map, "indent")?.map(|n| n.max(0.0) as u32),
            });
            applied.push("alignment");
        }
        let locked = opt_bool(args, "locked")?;
        let hidden = opt_bool(args, "hidden_formula")?;
        if locked.is_some() || hidden.is_some() {
            edit.protection = Some(ProtectionEdit { locked, hidden });
            applied.push("protection");
        }
        if !applied.is_empty() {
            vm.set_style_on_sheet(&key, r1, c1, r2, c2, &edit);
        }
        if let Some(code) = opt_str(args, "number_format")? {
            vm.set_number_format_on_sheet(&key, r1, c1, r2, c2, code);
            applied.push("number_format");
        }
        match opt_bool(args, "merge")? {
            Some(true) => {
                vm.merge_cells(&key, r1, c1, r2, c2)?;
                applied.push("merge");
            }
            Some(false) => {
                vm.unmerge_cells(&key, r1, c1, r2, c2)?;
                applied.push("unmerge");
            }
            None => {}
        }
        if applied.is_empty() {
            return Err("nothing to change: give at least one format setting".into());
        }
        Ok(json!({ "ok": true, "range": range_text(r1, c1, r2, c2), "applied": applied }))
    })
}
