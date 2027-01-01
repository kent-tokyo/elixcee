//! Charts, pictures and the VBA stored in a workbook.

use std::collections::HashMap;
use std::io::Read;
use std::path::Path;
use std::sync::Arc;

use elixcee::reader::{VbaModuleKind, read_vba_modules};
use elixcee::vm::{ChartOptions, ImageSpec, SheetChartSeries, Vm, image_format_and_size};
use serde_json::{Map, Value, json};

use super::{Server, ToolResult, opt_number, prop, tool, with_draft};
use crate::{ToolError, opt_bool, opt_str, opt_u64, parse_cell, path_string, req_str, sheet_title};

/// The largest picture file that may be inserted.
const MAX_IMAGE_BYTES: u64 = 10 * 1024 * 1024;
/// The most picture bytes one `read_images` call returns.
const MAX_RETURNED_BYTES: usize = 5 * 1024 * 1024;
const MAX_RETURNED_IMAGES: usize = 20;

pub(super) fn definitions() -> Vec<Value> {
    let mut read_images = tool(
        "read_images",
        "Read pictures",
        "See the pictures in the workbook file, with the sheet and cell each is anchored at. \
         Pictures added since opening are included only after saving.",
        json!({ "max_images": prop("integer", "Most pictures to return (default 5, at most 20).") }),
        &[],
        false,
    );
    read_images["annotations"]["readOnlyHint"] = json!(true);
    let mut read_vba = tool(
        "read_vba",
        "Read VBA",
        "Read the VBA source stored in the workbook file (.xlsm, .xlsb, .xls).",
        json!({ "module": prop("string", "Only this module.") }),
        &[],
        false,
    );
    read_vba["annotations"]["readOnlyHint"] = json!(true);
    vec![
        tool(
            "add_chart",
            "Add a chart",
            "Add a chart to a sheet, anchored at a cell. Each series takes a values range and \
             optionally a categories range and a name.",
            json!({
                "type": { "type": "string", "enum": ["bar", "line", "area", "pie", "doughnut", "scatter", "radar", "bubble"], "description": "bar is a column chart; set horizontal for bars." },
                "anchor": prop("string", "Top-left cell, e.g. \"E2\"."),
                "series": { "type": "array", "items": { "type": "object", "properties": { "values": { "type": "string" }, "categories": { "type": "string" }, "name": { "type": "string" }, "sizes": { "type": "string" } }, "required": ["values"] }, "description": "Ranges like \"B2:B10\" or \"Sheet2!B2:B10\"." },
                "title": prop("string", "Chart title."),
                "x_title": prop("string", "Category axis title."),
                "y_title": prop("string", "Value axis title."),
                "legend": { "type": "string", "enum": ["b", "r", "l", "t", "tr", "none"] },
                "stacked": prop("boolean", "Stack the series."),
                "horizontal": prop("boolean", "Horizontal bars."),
                "width_cm": prop("number", "Default 15."),
                "height_cm": prop("number", "Default 7.5."),
            }),
            &["type", "anchor", "series"],
            false,
        ),
        tool(
            "insert_image",
            "Insert a picture",
            "Insert a PNG, JPEG or GIF file from an allowed folder at a cell.",
            json!({
                "path": prop("string", "Picture file."),
                "cell": prop("string", "Top-left cell, e.g. \"B2\"."),
                "width_px": prop("integer", "Defaults to the picture's own width."),
                "height_px": prop("integer", "Defaults to the picture's own height."),
                "description": prop("string", "Alternative text."),
            }),
            &["path", "cell"],
            false,
        ),
        read_images,
        read_vba,
    ]
}

/// A chart range qualified with its sheet, as the chart XML needs.
fn reference(vm: &Vm, default_key: &str, text: &str) -> Result<String, ToolError> {
    let (sheet, range) = crate::split_sheet(Some(text), None);
    let key = match sheet {
        Some(name) => vm.resolve_sheet_key(Some(&name))?,
        None => default_key.to_string(),
    };
    let ((r1, c1), (r2, c2)) = crate::parse_range(&range.ok_or("range is empty")?)?;
    let title = sheet_title(vm, &key).replace('\'', "''");
    let cell = |r, c| format!("${}${r}", crate::column_letters(c));
    let first = cell(r1, c1);
    let last = cell(r2, c2);
    Ok(format!("'{title}'!{first}:{last}"))
}

pub(super) fn add_chart(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let chart_type = req_str(args, "type")?;
    let anchor_text = req_str(args, "anchor")?;
    let anchor = parse_cell(anchor_text).ok_or_else(|| format!("'{anchor_text}' is not a cell"))?;
    let Some(Value::Array(series)) = args.get("series") else {
        return Err("series must be a list".into());
    };
    if series.is_empty() || series.len() > 50 {
        return Err("give 1 to 50 series".into());
    }
    let width = opt_number(args, "width_cm")?.unwrap_or(15.0);
    let height = opt_number(args, "height_cm")?.unwrap_or(7.5);
    if !(1.0..=100.0).contains(&width) || !(1.0..=100.0).contains(&height) {
        return Err("width_cm and height_cm must be 1 to 100".into());
    }
    let legend = match opt_str(args, "legend")? {
        None => Some("r".to_string()),
        Some("none") => None,
        Some(pos @ ("b" | "r" | "l" | "t" | "tr")) => Some(pos.to_string()),
        Some(other) => return Err(format!("unknown legend position '{other}'").into()),
    };
    const EMU_PER_CM: f64 = 360_000.0;
    let options = ChartOptions {
        horizontal: opt_bool(args, "horizontal")?.unwrap_or(false),
        grouping: opt_bool(args, "stacked")?
            .unwrap_or(false)
            .then(|| "stacked".to_string()),
        x_title: opt_str(args, "x_title")?.map(str::to_string),
        y_title: opt_str(args, "y_title")?.map(str::to_string),
        legend,
        size_emu: ((width * EMU_PER_CM) as u64, (height * EMU_PER_CM) as u64),
        ..ChartOptions::default()
    };
    let title = opt_str(args, "title")?.map(str::to_string);
    with_draft(server, args, true, |vm| {
        let (key, _) = super::sheet_and_range(vm, args, "sheet_range")?;
        let mut list = Vec::new();
        for item in series {
            let item = item.as_object().ok_or("each series is an object")?;
            let values = reference(vm, &key, req_str(item, "values")?)?;
            let optional = |name: &str| -> Result<String, ToolError> {
                match opt_str(item, name)? {
                    Some(text) => reference(vm, &key, text),
                    None => Ok(String::new()),
                }
            };
            list.push(SheetChartSeries {
                values,
                categories: optional("categories")?,
                title: opt_str(item, "name")?.map(str::to_string),
                sizes: optional("sizes")?,
                style: Default::default(),
            });
        }
        vm.add_chart_on_sheet(&key, chart_type, list, anchor, title, options)?;
        Ok(json!({ "ok": true, "sheet": sheet_title(vm, &key), "anchor": anchor_text }))
    })
}

pub(super) fn insert_image(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let path = server.resolve_existing(req_str(args, "path")?)?;
    let size = std::fs::metadata(&path)
        .map_err(|e| format!("cannot read the picture: {e}"))?
        .len();
    if size > MAX_IMAGE_BYTES {
        return Err("the picture is larger than 10 MiB".into());
    }
    let data = std::fs::read(&path).map_err(|e| format!("cannot read the picture: {e}"))?;
    let (format, width, height) = image_format_and_size(&data)?;
    let cell_text = req_str(args, "cell")?;
    let (sheet, cell) = crate::split_sheet(Some(cell_text), opt_str(args, "sheet")?);
    let cell = cell.ok_or("cell is required")?;
    let (row, col) = parse_cell(&cell).ok_or_else(|| format!("'{cell}' is not a cell"))?;
    let pick = |name: &str, default: u32| -> Result<u32, ToolError> {
        match opt_u64(args, name)? {
            None => Ok(default),
            Some(n @ 1..=10_000) => Ok(n as u32),
            Some(_) => Err(format!("{name} must be 1 to 10000").into()),
        }
    };
    let image = ImageSpec {
        width_px: pick("width_px", width)?,
        height_px: pick("height_px", height)?,
        description: opt_str(args, "description")?.map(str::to_string),
        data: Arc::new(data),
        format,
        row,
        col,
    };
    with_draft(server, args, false, |vm| {
        let key = vm.resolve_sheet_key(sheet.as_deref())?;
        vm.add_image_on_sheet(&key, image);
        Ok(json!({ "ok": true, "sheet": sheet_title(vm, &key), "cell": cell }))
    })
}

/// The file of an open workbook.
fn source(server: &Server, args: &Map<String, Value>) -> Result<std::path::PathBuf, ToolError> {
    let id = req_str(args, "workbook_id")?;
    let workbook = server
        .workbooks
        .get(id)
        .ok_or_else(|| format!("no open workbook '{id}'"))?;
    workbook
        .path
        .clone()
        .ok_or_else(|| "this workbook has no file; open one or save it first".into())
}

pub(super) fn read_vba(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let path = source(server, args)?;
    let wanted = opt_str(args, "module")?;
    let modules: Vec<Value> = read_vba_modules(&path_string(&path)?)?
        .into_iter()
        .filter(|m| wanted.is_none_or(|w| m.name.eq_ignore_ascii_case(w)))
        .map(|m| {
            let kind = match m.kind {
                VbaModuleKind::Standard => "standard",
                VbaModuleKind::Class => "class",
                VbaModuleKind::Document => "document",
                VbaModuleKind::Form => "form",
            };
            json!({ "name": m.name, "kind": kind, "source": m.source, "lossy": m.lossy })
        })
        .collect();
    if modules.is_empty() && wanted.is_some() {
        return Err("no such module".into());
    }
    Ok(json!({ "modules": modules }))
}

pub(super) fn stored_vba(server: &Server, args: &Map<String, Value>) -> Result<String, ToolError> {
    if opt_str(args, "workbook_id")?.is_none() {
        return Err("give code, or a workbook_id whose file has macros".into());
    }
    let path = source(server, args)?;
    let code: String = read_vba_modules(&path_string(&path)?)?
        .into_iter()
        .filter(|m| matches!(m.kind, VbaModuleKind::Standard | VbaModuleKind::Document))
        .flat_map(|m| {
            m.source
                .lines()
                .filter(|l| !l.starts_with("Attribute "))
                .map(|l| format!("{l}\n"))
                .collect::<Vec<_>>()
        })
        .collect();
    if code.trim().is_empty() {
        return Err("the workbook file has no VBA code to run".into());
    }
    Ok(code)
}

pub(super) fn read_images(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let path = source(server, args)?;
    let limit = (opt_u64(args, "max_images")?.unwrap_or(5) as usize).min(MAX_RETURNED_IMAGES);
    let found = pictures(&path)?;
    let total = found.len();
    let mut listed = Vec::new();
    let mut images = Vec::new();
    let mut used = 0;
    let mut zip = open_zip(&path)?;
    for picture in found.into_iter().take(limit) {
        let data = part(&mut zip, &picture.media, MAX_RETURNED_BYTES)?;
        let Ok((format, width, height)) = image_format_and_size(&data) else {
            continue;
        };
        if used + data.len() > MAX_RETURNED_BYTES {
            break;
        }
        used += data.len();
        listed.push(json!({
            "sheet": picture.sheet, "cell": picture.cell,
            "format": format, "width_px": width, "height_px": height,
        }));
        images.push(json!({
            "type": "image",
            "data": base64(&data),
            "mimeType": format!("image/{format}"),
        }));
    }
    Ok(json!({ "total": total, "returned": listed, "_images": images }))
}

struct Picture {
    sheet: String,
    cell: Option<String>,
    media: String,
}

type Zip = zip::ZipArchive<std::fs::File>;

fn open_zip(path: &Path) -> Result<Zip, ToolError> {
    let file = std::fs::File::open(path).map_err(|e| format!("cannot open the file: {e}"))?;
    zip::ZipArchive::new(file)
        .map_err(|e| format!("pictures can be read from .xlsx and .xlsm files only: {e}").into())
}

/// A zip part, refused when larger than `max`.
fn part(zip: &mut Zip, name: &str, max: usize) -> Result<Vec<u8>, ToolError> {
    let entry = zip.by_name(name).map_err(|e| format!("{name}: {e}"))?;
    let mut data = Vec::new();
    entry
        .take(max as u64 + 1)
        .read_to_end(&mut data)
        .map_err(|e| format!("{name}: {e}"))?;
    if data.len() > max {
        return Err(format!("{name} is too large").into());
    }
    Ok(data)
}

fn text_part(zip: &mut Zip, name: &str) -> Option<String> {
    part(zip, name, 16 * 1024 * 1024)
        .ok()
        .map(|d| String::from_utf8_lossy(&d).into_owned())
}

/// The value of attribute `name` in the start tag `tag`.
pub(super) fn attribute(tag: &str, name: &str) -> Option<String> {
    let key = format!(" {name}=\"");
    let start = tag.find(&key)? + key.len();
    let end = start + tag[start..].find('"')?;
    Some(
        tag[start..end]
            .replace("&lt;", "<")
            .replace("&gt;", ">")
            .replace("&quot;", "\"")
            .replace("&apos;", "'")
            .replace("&amp;", "&"),
    )
}

/// The start tags whose name (with any prefix) is `name`.
pub(super) fn tags<'a>(xml: &'a str, name: &'a str) -> impl Iterator<Item = &'a str> {
    xml.split('<').filter(move |chunk| {
        let head = chunk
            .split([' ', '>', '/', '\t', '\r', '\n'])
            .next()
            .unwrap_or("");
        head.rsplit(':').next() == Some(name)
    })
}

/// `Id -> (type, part path)` of the relationships of `part_name`.
pub(super) fn relations(zip: &mut Zip, part_name: &str) -> HashMap<String, (String, String)> {
    let (dir, file) = part_name.rsplit_once('/').unwrap_or(("", part_name));
    let rels = format!("{dir}/_rels/{file}.rels");
    let Some(xml) = text_part(zip, &rels) else {
        return HashMap::new();
    };
    tags(&xml, "Relationship")
        .filter_map(|tag| {
            let id = attribute(tag, "Id")?;
            let kind = attribute(tag, "Type")?;
            let target = attribute(tag, "Target")?;
            let mut pieces: Vec<&str> = match target.strip_prefix('/') {
                Some(_) => Vec::new(),
                None => dir.split('/').collect(),
            };
            for piece in target.trim_start_matches('/').split('/') {
                match piece {
                    ".." => {
                        pieces.pop();
                    }
                    "." => {}
                    other => pieces.push(other),
                }
            }
            Some((id, (kind, pieces.join("/"))))
        })
        .collect()
}

/// The number inside the first `<name>` element of `xml`.
fn number(xml: &str, name: &str) -> Option<u32> {
    let chunk = tags(xml, name).next()?;
    chunk.split_once('>')?.1.trim().parse().ok()
}

fn pictures(path: &Path) -> Result<Vec<Picture>, ToolError> {
    let mut zip = open_zip(path)?;
    let workbook = text_part(&mut zip, "xl/workbook.xml").ok_or("not an .xlsx workbook")?;
    let sheets = relations(&mut zip, "xl/workbook.xml");
    let mut found = Vec::new();
    for tag in tags(&workbook, "sheet") {
        let (Some(name), Some(id)) = (attribute(tag, "name"), attribute(tag, "r:id")) else {
            continue;
        };
        let Some((_, sheet_part)) = sheets.get(&id) else {
            continue;
        };
        let sheet_part = sheet_part.clone();
        for (_, (kind, drawing)) in relations(&mut zip, &sheet_part) {
            if !kind.ends_with("/drawing") {
                continue;
            }
            let Some(xml) = text_part(&mut zip, &drawing) else {
                continue;
            };
            let media = relations(&mut zip, &drawing);
            // One piece per anchor element.
            for anchor in xml.split("Anchor>").filter(|a| a.contains("blip")) {
                let Some(embed) = tags(anchor, "blip").find_map(|t| attribute(t, "r:embed")) else {
                    continue;
                };
                let Some((_, target)) = media.get(&embed) else {
                    continue;
                };
                let cell = number(anchor, "col")
                    .zip(number(anchor, "row"))
                    .map(|(c, r)| crate::range_text(r + 1, c + 1, r + 1, c + 1));
                found.push(Picture {
                    sheet: name.clone(),
                    cell,
                    media: target.clone(),
                });
            }
        }
    }
    Ok(found)
}

fn base64(data: &[u8]) -> String {
    const TABLE: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(data.len().div_ceil(3) * 4);
    for chunk in data.chunks(3) {
        let b = [
            chunk[0],
            *chunk.get(1).unwrap_or(&0),
            *chunk.get(2).unwrap_or(&0),
        ];
        let n = u32::from(b[0]) << 16 | u32::from(b[1]) << 8 | u32::from(b[2]);
        for i in 0..4 {
            if i <= chunk.len() {
                out.push(TABLE[(n >> (18 - 6 * i)) as usize & 63] as char);
            } else {
                out.push('=');
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::base64;

    #[test]
    fn encodes_base64() {
        assert_eq!(base64(b""), "");
        assert_eq!(base64(b"f"), "Zg==");
        assert_eq!(base64(b"fo"), "Zm8=");
        assert_eq!(base64(b"foo"), "Zm9v");
        assert_eq!(base64(b"foobar"), "Zm9vYmFy");
    }
}
