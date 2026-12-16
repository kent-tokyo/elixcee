//! CSV and TSV conversion to and from workbooks, behind `elixcee convert`.
//!
//! The rules match Python's `elixcee.csv`. Reading turns plain decimal
//! numbers into numbers, but codes such as `007`, `+81`, `1e5` and digit
//! strings too long for an exact Excel number stay text. A cell that starts
//! with `=` stays literal text and never becomes a formula. Writing uses the
//! cached cell values: dates in ISO form, booleans as `TRUE`/`FALSE` and
//! errors as their Excel text (`#DIV/0!`).
//!
//! ```no_run
//! use elixcee::delimited::{delimited_to_xlsx, xlsx_to_delimited, TextOptions};
//!
//! delimited_to_xlsx("in.tsv", "out.xlsx", &TextOptions::for_path("in.tsv")).unwrap();
//! xlsx_to_delimited("out.xlsx", "back.csv", None, &TextOptions::for_path("back.csv")).unwrap();
//! ```

use std::collections::HashMap;

use crate::reader::{self, ReadOptions, SheetCell};
use crate::stream_writer::XlsxStreamWriter;
use crate::types::Variant;

/// How delimited text is read or written.
#[derive(Clone, Debug)]
pub struct TextOptions {
    /// Field separator (`,` for CSV, `\t` for TSV).
    pub delimiter: char,
    /// Reading: turn plain decimal numbers into numbers (default `true`).
    pub convert: bool,
    /// Writing: start the file with a UTF-8 BOM, which Excel on Windows needs
    /// to detect UTF-8 (default `false`).
    pub bom: bool,
}

impl Default for TextOptions {
    fn default() -> Self {
        Self {
            delimiter: ',',
            convert: true,
            bom: false,
        }
    }
}

impl TextOptions {
    /// Defaults with the delimiter chosen from the path: a tab for `.tsv` and
    /// `.tab`, a comma otherwise.
    pub fn for_path(path: &str) -> Self {
        Self {
            delimiter: delimiter_for_path(path),
            ..Self::default()
        }
    }
}

/// A tab for `.tsv`/`.tab` paths, a comma otherwise.
pub fn delimiter_for_path(path: &str) -> char {
    if is_tab_path(path) { '\t' } else { ',' }
}

fn extension(path: &str) -> String {
    std::path::Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
}

fn is_tab_path(path: &str) -> bool {
    matches!(extension(path).as_str(), "tsv" | "tab")
}

/// Whether the path names delimited text (`.csv`, `.tsv`, `.tab`, `.txt`).
pub fn is_text_path(path: &str) -> bool {
    matches!(extension(path).as_str(), "csv" | "tsv" | "tab" | "txt")
}

/// Split delimited text into rows of fields (RFC 4180 quoting: a field that
/// starts with `"` may hold delimiters, line breaks and doubled `""`).
pub fn parse_delimited(text: &str, delimiter: char) -> Vec<Vec<String>> {
    let text = text.strip_prefix('\u{feff}').unwrap_or(text);
    let mut rows: Vec<Vec<String>> = Vec::new();
    let mut row: Vec<String> = Vec::new();
    let mut field = String::new();
    let mut chars = text.chars().peekable();
    let mut in_quotes = false;
    let mut field_started = false;
    let mut line_has_content = false;
    while let Some(c) = chars.next() {
        if in_quotes {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    in_quotes = false;
                }
            } else {
                field.push(c);
            }
            continue;
        }
        match c {
            '"' if !field_started => {
                in_quotes = true;
                field_started = true;
                line_has_content = true;
            }
            c if c == delimiter => {
                row.push(std::mem::take(&mut field));
                field_started = false;
                line_has_content = true;
            }
            '\r' | '\n' => {
                if c == '\r' && chars.peek() == Some(&'\n') {
                    chars.next();
                }
                if line_has_content {
                    row.push(std::mem::take(&mut field));
                }
                rows.push(std::mem::take(&mut row));
                field_started = false;
                line_has_content = false;
            }
            c => {
                field.push(c);
                field_started = true;
                line_has_content = true;
            }
        }
    }
    if line_has_content {
        row.push(field);
        rows.push(row);
    }
    while rows.last().is_some_and(|r| r.iter().all(String::is_empty)) {
        rows.pop();
    }
    rows
}

const MAX_EXACT_INT: u64 = 1 << 53;

/// The cell value for one field: empty → empty, plain decimal → number,
/// anything else → text.
pub fn convert_field(text: &str, convert: bool) -> Variant {
    if text.is_empty() {
        return Variant::Empty;
    }
    if convert && is_plain_number(text) {
        if text.contains('.') {
            if let Ok(value) = text.parse::<f64>() {
                return Variant::Float(value);
            }
        } else if let Ok(value) = text.parse::<i64>()
            && value.unsigned_abs() <= MAX_EXACT_INT
        {
            return Variant::Integer(value);
        }
    }
    Variant::Str(text.to_string())
}

/// `-?(0|[1-9][0-9]*)(\.[0-9]+)?`, so leading zeros and exponents stay text.
fn is_plain_number(text: &str) -> bool {
    let digits = text.strip_prefix('-').unwrap_or(text);
    let (int, frac) = match digits.split_once('.') {
        Some((int, frac)) => (int, Some(frac)),
        None => (digits, None),
    };
    let int_ok = int == "0"
        || (!int.is_empty() && !int.starts_with('0') && int.bytes().all(|b| b.is_ascii_digit()));
    let frac_ok = frac.is_none_or(|f| !f.is_empty() && f.bytes().all(|b| b.is_ascii_digit()));
    int_ok && frac_ok
}

/// Convert a CSV/TSV file to a single-sheet `.xlsx` (sheet `Sheet1`).
/// The input must be UTF-8 (a BOM is allowed). Returns the number of rows.
pub fn delimited_to_xlsx(source: &str, dest: &str, options: &TextOptions) -> Result<usize, String> {
    let bytes = std::fs::read(source).map_err(|e| format!("{source}: {e}"))?;
    let text = String::from_utf8(bytes)
        .map_err(|_| format!("{source}: not UTF-8 text (save it as UTF-8 first)"))?;
    let rows = parse_delimited(&text, options.delimiter);
    let width = rows.iter().map(Vec::len).max().unwrap_or(0);
    let mut writer = XlsxStreamWriter::create(dest)?;
    let mut cells: Vec<Variant> = Vec::with_capacity(width);
    for row in &rows {
        cells.clear();
        cells.extend(row.iter().map(|f| convert_field(f, options.convert)));
        writer.append_row(&cells)?;
    }
    writer.finish()?;
    Ok(rows.len())
}

/// Write one sheet of a workbook (`.xlsx`/`.xlsm`/`.ods`, and `.xls`/`.xlsb`
/// with the `legacy-formats` feature) as CSV/TSV. *sheet* defaults to the
/// first sheet. Returns the number of rows written.
pub fn xlsx_to_delimited(
    source: &str,
    dest: &str,
    sheet: Option<&str>,
    options: &TextOptions,
) -> Result<usize, String> {
    let text = workbook_to_delimited(source, sheet, options)?;
    let rows = text.matches("\r\n").count();
    let mut bytes = Vec::with_capacity(text.len() + 3);
    if options.bom {
        bytes.extend_from_slice("\u{feff}".as_bytes());
    }
    bytes.extend_from_slice(text.as_bytes());
    std::fs::write(dest, bytes).map_err(|e| format!("{dest}: {e}"))?;
    Ok(rows)
}

/// The text [`xlsx_to_delimited`] would write (without a BOM).
pub fn workbook_to_delimited(
    source: &str,
    sheet: Option<&str>,
    options: &TextOptions,
) -> Result<String, String> {
    let mut sheets = reader::read_workbook_with_options(source, &ReadOptions::default())?;
    let index = match sheet {
        None => {
            if sheets.is_empty() {
                return Err("Workbook has no sheets".to_string());
            }
            0
        }
        Some(wanted) => {
            let wanted = wanted.to_lowercase();
            sheets
                .iter()
                .position(|s| s.name.to_lowercase() == wanted)
                .ok_or_else(|| format!("sheet not found: {}", sheet.unwrap_or_default()))?
        }
    };
    let ws = sheets.swap_remove(index);
    Ok(render_sheet(
        &ws.cells,
        &ws.cell_number_formats,
        options.delimiter,
    ))
}

fn render_sheet(
    cells: &HashMap<(u32, u32), SheetCell>,
    formats: &HashMap<(u32, u32), String>,
    delimiter: char,
) -> String {
    let rows = cells.keys().map(|k| k.0).max().unwrap_or(0);
    let cols = cells.keys().map(|k| k.1).max().unwrap_or(0);
    let mut out = String::new();
    let mut fields: Vec<String> = Vec::with_capacity(cols as usize);
    for r in 1..=rows {
        fields.clear();
        for c in 1..=cols {
            fields.push(match cells.get(&(r, c)) {
                None => String::new(),
                Some(cell) => format_cell(cell, formats.get(&(r, c)).map(String::as_str)),
            });
        }
        if fields.len() == 1 && fields[0].is_empty() {
            out.push_str("\"\"");
        } else {
            for (i, field) in fields.iter().enumerate() {
                if i > 0 {
                    out.push(delimiter);
                }
                push_field(&mut out, field, delimiter);
            }
        }
        out.push_str("\r\n");
    }
    out
}

fn push_field(out: &mut String, field: &str, delimiter: char) {
    if field.contains([delimiter, '"', '\r', '\n']) {
        out.push('"');
        out.push_str(&field.replace('"', "\"\""));
        out.push('"');
    } else {
        out.push_str(field);
    }
}

fn format_cell(cell: &SheetCell, number_format: Option<&str>) -> String {
    match cell {
        SheetCell::Str(s) => s.clone(),
        SheetCell::Bool(true) => "TRUE".to_string(),
        SheetCell::Bool(false) => "FALSE".to_string(),
        SheetCell::Error(e) => e.as_str().to_string(),
        SheetCell::Integer(i) => match number_format.filter(|f| is_date_format(f)) {
            Some(code) => format_date(*i as f64, code).unwrap_or_else(|| i.to_string()),
            None => i.to_string(),
        },
        SheetCell::Float(f) => match number_format.filter(|f| is_date_format(f)) {
            Some(code) => format_date(*f, code).unwrap_or_else(|| format_float(*f)),
            None => format_float(*f),
        },
    }
}

fn format_float(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        format!("{value}")
    }
}

/// The format code with quoted text and `[...]` sections removed.
fn strip_literals(code: &str) -> String {
    let mut out = String::new();
    let mut chars = code.chars();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for d in chars.by_ref() {
                    if d == '"' {
                        break;
                    }
                }
            }
            '[' => {
                for d in chars.by_ref() {
                    if d == ']' {
                        break;
                    }
                }
            }
            '\\' => {
                chars.next();
            }
            _ => out.push(c),
        }
    }
    out
}

fn is_date_format(code: &str) -> bool {
    if code.eq_ignore_ascii_case("general") {
        return false;
    }
    strip_literals(code)
        .chars()
        .any(|c| matches!(c.to_ascii_lowercase(), 'd' | 'm' | 'y' | 'h' | 's'))
}

/// ISO text for a date/time serial (1900 date system), like Python's writer:
/// `YYYY-MM-DD`, `HH:MM:SS` or `YYYY-MM-DD HH:MM:SS`.
fn format_date(serial: f64, code: &str) -> Option<String> {
    if !serial.is_finite() || serial < 0.0 {
        return None;
    }
    let stripped = strip_literals(code).to_ascii_lowercase();
    let has_time = stripped.contains(['h', 's']);
    let has_date = stripped.contains(['d', 'y']) || (stripped.contains('m') && !has_time);
    let millis = (serial * 86_400_000.0).round() as i64;
    let days = millis.div_euclid(86_400_000);
    let rem = millis.rem_euclid(86_400_000);
    let time = {
        let (secs, ms) = (rem / 1000, rem % 1000);
        let mut t = format!("{:02}:{:02}:{:02}", secs / 3600, secs / 60 % 60, secs % 60);
        if ms != 0 {
            t.push_str(&format!(".{:06}", ms * 1000));
        }
        t
    };
    if has_time && !has_date && days == 0 {
        return Some(time);
    }
    if days < 1 {
        return None;
    }
    let (y, m, d) = crate::types::serial_to_ymd(days);
    let date = format!("{y:04}-{m:02}-{d:02}");
    Some(if rem == 0 {
        date
    } else {
        format!("{date} {time}")
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_quotes_line_breaks_and_tabs() {
        let rows = parse_delimited("\u{feff}a,\"b,\"\"c\"\"\"\r\n\"x\ny\",\r\n\r\n", ',');
        assert_eq!(rows, vec![vec!["a", "b,\"c\""], vec!["x\ny", ""]]);
        let rows = parse_delimited("a\tb, c\n\n1\t2", '\t');
        assert_eq!(rows, vec![vec!["a", "b, c"], vec![], vec!["1", "2"]]);
    }

    #[test]
    fn converts_only_plain_numbers() {
        assert_eq!(convert_field("12", true), Variant::Integer(12));
        assert_eq!(convert_field("-0.5", true), Variant::Float(-0.5));
        for text in [
            "007",
            "+81",
            "1e5",
            "1.",
            ".5",
            "=1+1",
            "12345678901234567890",
        ] {
            assert_eq!(
                convert_field(text, true),
                Variant::Str(text.into()),
                "{text}"
            );
        }
        assert_eq!(convert_field("12", false), Variant::Str("12".into()));
        assert_eq!(convert_field("", true), Variant::Empty);
    }

    #[test]
    fn formats_dates_and_numbers() {
        assert_eq!(
            format_date(46_354.0, "yyyy-mm-dd").as_deref(),
            Some("2026-11-28")
        );
        assert_eq!(format_date(0.5, "h:mm").as_deref(), Some("12:00:00"));
        assert_eq!(
            format_date(46_354.25, "m/d/yy h:mm").as_deref(),
            Some("2026-11-28 06:00:00")
        );
        assert!(!is_date_format("0.00"));
        assert!(!is_date_format("\"days\" 0"));
        assert_eq!(format_float(3.0), "3");
        assert_eq!(format_float(2.5), "2.5");
    }

    #[test]
    fn quotes_fields_that_need_it() {
        let mut out = String::new();
        push_field(&mut out, "a\tb", '\t');
        push_field(&mut out, "a,b", '\t');
        assert_eq!(out, "\"a\tb\"a,b");
    }

    #[test]
    fn options_and_cell_rendering() {
        let o = TextOptions::default();
        assert_eq!((o.delimiter, o.convert, o.bom), (',', true, false));
        assert_eq!(TextOptions::for_path("x.tsv").delimiter, '\t');
        assert_eq!(TextOptions::for_path("x.csv").delimiter, ',');
        assert_eq!(format_cell(&SheetCell::Bool(true), None), "TRUE");
        assert_eq!(format_cell(&SheetCell::Bool(false), None), "FALSE");
        assert_eq!(
            format_cell(&SheetCell::Error(crate::vm::ExcelError::DivZero), None),
            "#DIV/0!"
        );
        assert_eq!(
            format_cell(&SheetCell::Integer(45000), Some("yyyy-mm-dd")),
            "2023-03-15"
        );
        assert_eq!(
            format_cell(&SheetCell::Integer(-1), Some("yyyy-mm-dd")),
            "-1"
        );
        assert_eq!(
            format_cell(&SheetCell::Float(0.5), Some("hh:mm")),
            "12:00:00"
        );
        assert_eq!(format_cell(&SheetCell::Float(-2.0), Some("d/m")), "-2");
        assert_eq!(format_cell(&SheetCell::Float(1.5), Some("General")), "1.5");
        assert_eq!(
            format_cell(&SheetCell::Float(45000.25), Some("[$-409]d \"day\" h\\h")),
            "2023-03-15 06:00:00"
        );
        assert_eq!(
            format_date(0.5 + 0.0005 / 86.4, "h:mm:ss").as_deref(),
            Some("12:00:00.500000")
        );
        assert_eq!(format_date(f64::NAN, "d"), None);
        assert_eq!(format_date(0.25, "d-m-y"), None);
        assert!(!is_date_format("0.00\"days\""));
        assert!(!is_date_format("general"));
    }

    #[test]
    fn single_empty_column_rows_stay_visible() {
        let mut cells = HashMap::new();
        cells.insert((2, 1), SheetCell::Str("x".into()));
        assert_eq!(render_sheet(&cells, &HashMap::new(), ','), "\"\"\r\nx\r\n");
    }

    #[test]
    fn workbook_round_trip_with_bom_and_sheet_errors() {
        let dir = std::env::temp_dir().join(format!("elixcee_delim_{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let csv = dir.join("a.csv");
        std::fs::write(&csv, "a,1\nb,2.5\n").unwrap();
        let xlsx = dir.join("a.xlsx");
        let (csv, xlsx) = (csv.to_str().unwrap(), xlsx.to_str().unwrap());
        assert_eq!(
            delimited_to_xlsx(csv, xlsx, &TextOptions::default()).unwrap(),
            2
        );
        let out = dir.join("b.csv");
        let out = out.to_str().unwrap();
        let options = TextOptions {
            bom: true,
            ..TextOptions::default()
        };
        assert_eq!(
            xlsx_to_delimited(xlsx, out, Some("SHEET1"), &options).unwrap(),
            2
        );
        assert_eq!(
            std::fs::read_to_string(out).unwrap(),
            "\u{feff}a,1\r\nb,2.5\r\n"
        );
        let err = workbook_to_delimited(xlsx, Some("nope"), &options).unwrap_err();
        assert!(err.contains("sheet not found: nope"), "{err}");
        let bad = dir.join("bad.csv");
        std::fs::write(&bad, [0xffu8, 0xfe]).unwrap();
        let err = delimited_to_xlsx(bad.to_str().unwrap(), xlsx, &options).unwrap_err();
        assert!(err.contains("not UTF-8"), "{err}");
        assert!(delimited_to_xlsx("/nonexistent/x.csv", xlsx, &options).is_err());
        assert!(xlsx_to_delimited(xlsx, "/nonexistent/dir/x.csv", None, &options).is_err());
        std::fs::remove_dir_all(&dir).ok();
    }
}
