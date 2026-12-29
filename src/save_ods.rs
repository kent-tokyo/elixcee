//! OpenDocument output: `.ods`, `.ots` (template) and `.fods` (one XML file).
//!
//! Values, formulas (translated to OpenFormula), merged ranges and number,
//! percentage, date and time formats are written. A formula with no
//! OpenFormula equivalent here (defined names, table or external
//! references) is left out and its cached value kept.

use super::*;
use std::fmt::Write as _;

mod formats;
mod formula;

use formats::{Style, Styles, ValueKind};

const MIME_ODS: &str = "application/vnd.oasis.opendocument.spreadsheet";
const MIME_OTS: &str = "application/vnd.oasis.opendocument.spreadsheet-template";
/// The most cells a single merged range may cover and still be written.
const MAX_MERGE_CELLS: u64 = 1_000_000;

const NAMESPACES: &str = concat!(
    r#" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0""#,
    r#" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0""#,
    r#" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0""#,
    r#" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0""#,
    r#" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0""#,
    r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#,
    r#" office:version="1.2""#,
);

fn has_extension(path: &str, extension: &str) -> bool {
    std::path::Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case(extension))
}

/// Whether `path` names one of the OpenDocument outputs.
pub(super) fn is_opendocument_path(path: &str) -> bool {
    ["ods", "ots", "fods"]
        .iter()
        .any(|extension| has_extension(path, extension))
}

pub(super) fn save_ods_impl(vm: &Vm, path: &str) -> Result<(), String> {
    use std::io::{Cursor, Write};
    use zip::CompressionMethod;
    use zip::write::ZipWriter;

    let mimetype = if has_extension(path, "ots") {
        MIME_OTS
    } else {
        MIME_ODS
    };
    let (styles, body) = build_ods_body(vm);
    if has_extension(path, "fods") {
        let document = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document{NAMESPACES} \
             office:mimetype=\"{mimetype}\">\n{styles}{body}</office:document>\n"
        );
        return write_output_atomically(path, document.as_bytes());
    }

    let cursor = Cursor::new(Vec::<u8>::new());
    let mut zip = ZipWriter::new(cursor);
    let stored =
        zip::write::SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let deflated =
        zip::write::SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    // `mimetype` must be stored uncompressed and come first (ODF spec).
    zip.start_file("mimetype", stored)
        .map_err(|e| e.to_string())?;
    zip.write_all(mimetype.as_bytes())
        .map_err(|e| e.to_string())?;
    zip.start_file("META-INF/manifest.xml", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(build_ods_manifest(mimetype).as_bytes())
        .map_err(|e| e.to_string())?;
    let content = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content{NAMESPACES}>\n\
         {styles}{body}</office:document-content>\n"
    );
    zip.start_file("content.xml", deflated)
        .map_err(|e| e.to_string())?;
    zip.write_all(content.as_bytes())
        .map_err(|e| e.to_string())?;

    let data = zip.finish().map_err(|e| e.to_string())?.into_inner();
    write_output_atomically(path, &data)
}

fn build_ods_manifest(mimetype: &str) -> String {
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8"?>"#,
            "\n",
            r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">"#,
            "\n",
            r#" <manifest:file-entry manifest:media-type="{}" manifest:version="1.2" manifest:full-path="/"/>"#,
            "\n",
            r#" <manifest:file-entry manifest:media-type="text/xml" manifest:full-path="content.xml"/>"#,
            "\n</manifest:manifest>\n",
        ),
        mimetype
    )
}

/// What one written position holds.
enum Slot<'a> {
    Cell(Option<&'a vm::CellContent>, Option<(u32, u32)>),
    /// Hidden under a merged range.
    Covered(Option<&'a vm::CellContent>),
}

/// The `<office:automatic-styles>` and `<office:body>` elements.
fn build_ods_body(vm: &Vm) -> (String, String) {
    let mut styles = Styles::default();
    let date1904 = vm.workbook_date1904();
    let mut out = String::from("<office:body><office:spreadsheet>\n");

    // Tabs in workbook order, under their display names (not the
    // lowercase keys in alphabetical order).
    for sheet_name in &vm.xl.sheet_order {
        let escaped = attribute_escape(&vm.sheet_display_name(sheet_name));
        out.push_str(&format!("<table:table table:name=\"{escaped}\">\n"));

        // The cells are already in row then column order; only merged ranges
        // need a map to fill in their covered positions.
        let filled = vm
            .get_sheet_cells(sheet_name)
            .into_iter()
            .flat_map(|cells| cells.iter())
            .filter(|(_, content)| {
                !matches!(content.value, Variant::Empty) || content.formula.is_some()
            })
            .map(|(position, content)| (*position, Slot::Cell(Some(content), None)));
        let merges = vm
            .xl
            .merged_ranges
            .get(sheet_name)
            .filter(|merges| !merges.is_empty());
        let slots: Vec<((u32, u32), Slot<'_>)> = match merges {
            None => filled.collect(),
            Some(merges) => {
                let mut slots: std::collections::BTreeMap<_, _> = filled.collect();
                for &((top, left), (bottom, right)) in merges {
                    let area = u64::from(bottom.saturating_sub(top) + 1)
                        * u64::from(right.saturating_sub(left) + 1);
                    if area > MAX_MERGE_CELLS {
                        continue;
                    }
                    for row in top..=bottom {
                        for col in left..=right {
                            let content = match slots.get(&(row, col)) {
                                Some(Slot::Cell(content, _)) | Some(Slot::Covered(content)) => {
                                    *content
                                }
                                None => None,
                            };
                            let slot = if (row, col) == (top, left) {
                                Slot::Cell(content, Some((bottom - top + 1, right - left + 1)))
                            } else {
                                Slot::Covered(content)
                            };
                            slots.insert((row, col), slot);
                        }
                    }
                }
                slots.into_iter().collect()
            }
        };
        let number_formats = vm.xl.cell_number_formats.get(sheet_name);

        let columns = slots.iter().map(|((_, c), _)| *c).max().unwrap_or(1);
        out.push_str(&format!(
            "<table:table-column table:number-columns-repeated=\"{columns}\"/>\n"
        ));
        let (mut row, mut col) = (0u32, 0u32);
        for &((r, c), ref slot) in &slots {
            if r != row {
                if row != 0 {
                    out.push_str("</table:table-row>\n");
                }
                let skipped = r - row - 1;
                if skipped > 0 {
                    out.push_str(&format!(
                        "<table:table-row table:number-rows-repeated=\"{skipped}\"><table:table-cell/></table:table-row>\n"
                    ));
                }
                out.push_str("<table:table-row>");
                row = r;
                col = 0;
            }
            let skipped = c - col - 1;
            if skipped > 0 {
                let _ = write!(
                    out,
                    "<table:table-cell table:number-columns-repeated=\"{skipped}\"/>"
                );
            }
            col = c;
            let code = number_formats
                .and_then(|formats| formats.get(&(r, c)))
                .map(String::as_str);
            match slot {
                Slot::Cell(content, span) => write_cell(
                    &mut out,
                    "table:table-cell",
                    *content,
                    *span,
                    code,
                    date1904,
                    &mut styles,
                ),
                Slot::Covered(content) => write_cell(
                    &mut out,
                    "table:covered-table-cell",
                    *content,
                    None,
                    code,
                    date1904,
                    &mut styles,
                ),
            }
        }
        if row != 0 {
            out.push_str("</table:table-row>\n");
        } else {
            out.push_str("<table:table-row><table:table-cell/></table:table-row>\n");
        }
        out.push_str("</table:table>\n");
    }

    out.push_str("</office:spreadsheet></office:body>\n");
    (styles.to_xml(), out)
}

fn write_cell(
    out: &mut String,
    element: &str,
    content: Option<&vm::CellContent>,
    span: Option<(u32, u32)>,
    code: Option<&str>,
    date1904: bool,
    styles: &mut Styles,
) {
    out.push('<');
    out.push_str(element);
    if let Some((rows, cols)) = span {
        let _ = write!(
            out,
            " table:number-rows-spanned=\"{rows}\" table:number-columns-spanned=\"{cols}\""
        );
    }
    let Some(content) = content else {
        out.push_str("/>");
        return;
    };
    if let Some(formula) = content
        .formula
        .as_deref()
        .and_then(formula::excel_formula_to_odf)
    {
        out.push_str(&format!(
            " table:formula=\"{}\"",
            attribute_escape(&formula)
        ));
    }

    let mut style = code.and_then(Style::from_code);
    if style.is_none() && matches!(content.value, Variant::Date(_)) {
        style = Style::from_code("yyyy-mm-dd");
    }
    let kind = style.as_ref().map(Style::kind);
    let number = match content.value {
        Variant::Integer(n) => Some(n as f64),
        Variant::Float(f) if f.is_finite() => Some(f),
        Variant::Date(serial) => Some(serial as f64),
        _ => None,
    };
    if number.is_some()
        && let Some(style) = style
    {
        out.push_str(&format!(
            " table:style-name=\"{}\"",
            styles.cell_style(style)
        ));
    }

    let text = match (&content.value, number) {
        (_, Some(value)) => {
            let dated = match kind {
                Some(ValueKind::Date) => iso_date_time(value, date1904).map(|iso| {
                    (
                        format!(" office:value-type=\"date\" office:date-value=\"{iso}\""),
                        iso,
                    )
                }),
                Some(ValueKind::Time) if value >= 0.0 => {
                    let iso = iso_duration(value);
                    Some((
                        format!(" office:value-type=\"time\" office:time-value=\"{iso}\""),
                        iso,
                    ))
                }
                _ => None,
            };
            match dated {
                Some((attributes, iso)) => {
                    out.push_str(&attributes);
                    Some(iso)
                }
                None => {
                    let value_type = if kind == Some(ValueKind::Percentage) {
                        "percentage"
                    } else {
                        "float"
                    };
                    let number = value.to_string();
                    let _ = write!(
                        out,
                        " office:value-type=\"{value_type}\" office:value=\"{number}\""
                    );
                    Some(number)
                }
            }
        }
        (Variant::Boolean(b), _) => {
            let _ = write!(
                out,
                " office:value-type=\"boolean\" office:boolean-value=\"{b}\""
            );
            Some(if *b { "TRUE" } else { "FALSE" }.to_string())
        }
        (Variant::Str(s), _) => {
            out.push_str(" office:value-type=\"string\"");
            Some(s.to_string())
        }
        (Variant::Error(e), _) => {
            out.push_str(" office:value-type=\"string\"");
            Some(e.as_str().to_string())
        }
        _ => None,
    };
    match text {
        Some(text) => {
            out.push('>');
            for line in text.split('\n') {
                out.push_str("<text:p>");
                paragraph_escape(out, line);
                out.push_str("</text:p>");
            }
            out.push_str("</");
            out.push_str(element);
            out.push('>');
        }
        None => out.push_str("/>"),
    }
}

/// An Excel serial as `yyyy-mm-dd` or `yyyy-mm-ddThh:mm:ss`.
pub(super) fn iso_date_time(serial: f64, date1904: bool) -> Option<String> {
    let serial = serial + if date1904 { 1462.0 } else { 0.0 };
    // 9999-12-31 is the last date Excel has.
    if !(1.0..2_958_466.0).contains(&serial) {
        return None;
    }
    let total = (serial * 86_400.0).round() as i64;
    let (days, seconds) = (total / 86_400, total % 86_400);
    let date = crate::types::serial_to_display(days);
    Some(if seconds == 0 {
        date
    } else {
        format!(
            "{date}T{:02}:{:02}:{:02}",
            seconds / 3600,
            seconds / 60 % 60,
            seconds % 60
        )
    })
}

/// A fraction of days as an ISO 8601 duration.
fn iso_duration(days: f64) -> String {
    let total = (days * 86_400.0).round() as u64;
    format!(
        "PT{:02}H{:02}M{:02}S",
        total / 3600,
        total / 60 % 60,
        total % 60
    )
}

/// Characters XML 1.0 cannot hold are dropped.
fn xml_allowed(c: char) -> bool {
    matches!(c, '\t' | '\n' | '\r') || (c >= ' ' && !matches!(c, '\u{fffe}' | '\u{ffff}'))
}

fn push_escaped(out: &mut String, c: char) {
    match c {
        '&' => out.push_str("&amp;"),
        '<' => out.push_str("&lt;"),
        '>' => out.push_str("&gt;"),
        '"' => out.push_str("&quot;"),
        '\r' => out.push_str("&#13;"),
        c if xml_allowed(c) => out.push(c),
        _ => {}
    }
}

pub(super) fn attribute_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '\t' => out.push_str("&#9;"),
            '\n' => out.push_str("&#10;"),
            c => push_escaped(&mut out, c),
        }
    }
    out
}

/// Paragraph text, where ODF collapses runs of spaces: every space after the
/// first, and a leading or trailing one, is written as `<text:s/>`.
fn paragraph_escape(out: &mut String, line: &str) {
    let mut chars = line.chars().peekable();
    let mut at_start = true;
    while let Some(c) = chars.next() {
        match c {
            ' ' => {
                let mut count = 1;
                while chars.peek() == Some(&' ') {
                    chars.next();
                    count += 1;
                }
                if !at_start && chars.peek().is_some() {
                    out.push(' ');
                    count -= 1;
                }
                if count > 0 {
                    out.push_str(&format!("<text:s text:c=\"{count}\"/>"));
                }
            }
            '\t' => out.push_str("<text:tab/>"),
            c => push_escaped(out, c),
        }
        at_start = false;
    }
}
