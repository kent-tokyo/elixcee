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
    /// Text encoding label such as `shift_jis`, `gbk`, `big5` or `euc-kr`
    /// (WHATWG names; needs the `legacy-formats` feature). Reading without
    /// one takes a UTF-8/UTF-16 BOM, then UTF-8, then Shift_JIS (CP932);
    /// writing without one writes UTF-8.
    pub encoding: Option<String>,
    /// Decimal separator: `.` (default) or `,` for files from German,
    /// French, Hungarian and most other European locales. Reading turns
    /// `3,5` into 3.5; writing writes 3.5 as `3,5`.
    pub decimal: char,
    /// Reading: the thousands separator to accept inside numbers, such as
    /// `.` (`1.234,5`), a space (`1 234,5`; also the no-break spaces Excel
    /// writes) or `'` (`1'234.5`). Groups must have three digits, so
    /// `1.23` stays text when `.` is the thousands separator. `None`
    /// (default) accepts no separator. Writing never groups digits.
    pub thousands: Option<char>,
}

impl Default for TextOptions {
    fn default() -> Self {
        Self {
            delimiter: ',',
            convert: true,
            bom: false,
            encoding: None,
            decimal: '.',
            thousands: None,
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
    convert_field_with(text, convert, '.', None)
}

/// Like [`convert_field`], with the decimal and thousands separators of
/// [`TextOptions`]: `convert_field_with("1 234,5", true, ',', Some(' '))` is
/// 1234.5.
pub fn convert_field_with(
    text: &str,
    convert: bool,
    decimal: char,
    thousands: Option<char>,
) -> Variant {
    if text.is_empty() {
        return Variant::Empty;
    }
    if convert {
        let normalized = if decimal == '.' && thousands.is_none() {
            None
        } else {
            normalize_number(text, decimal, thousands)
        };
        let plain = normalized.as_deref().unwrap_or(text);
        if (normalized.is_some() || (decimal == '.' && thousands.is_none()))
            && is_plain_number(plain)
        {
            if plain.contains('.') {
                if let Ok(value) = plain.parse::<f64>() {
                    return Variant::Float(value);
                }
            } else if let Ok(value) = plain.parse::<i64>()
                && value.unsigned_abs() <= MAX_EXACT_INT
            {
                return Variant::Integer(value);
            }
        }
    }
    Variant::Str(text.to_string().into())
}

/// `text` rewritten with `.` as the decimal point and no grouping, or
/// `None` when it uses the separators wrongly (a group that isn't three
/// digits, a `.` when `,` is the decimal separator).
fn normalize_number(text: &str, decimal: char, thousands: Option<char>) -> Option<String> {
    let is_group = |c: char| match thousands {
        Some(t) if t == c => true,
        // Excel writes a no-break or narrow no-break space where the
        // locale groups with a space (fr, hu, pl, ru, ...).
        Some(' ' | '\u{a0}' | '\u{202f}') => matches!(c, ' ' | '\u{a0}' | '\u{202f}'),
        _ => false,
    };
    let (sign, digits) = match text.strip_prefix('-') {
        Some(rest) => ("-", rest),
        None => ("", text),
    };
    let (int, frac) = match digits.split_once(decimal) {
        Some((int, frac)) => (int, Some(frac)),
        None => (digits, None),
    };
    let mut out = String::with_capacity(text.len());
    out.push_str(sign);
    let groups: Vec<&str> = int.split(is_group).collect();
    if groups.len() > 1 {
        let first = groups[0];
        if first.is_empty() || first.len() > 3 || groups[1..].iter().any(|g| g.len() != 3) {
            return None;
        }
    }
    for group in &groups {
        if !group.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        out.push_str(group);
    }
    if let Some(frac) = frac {
        if !frac.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        out.push('.');
        out.push_str(frac);
    }
    Some(out)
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
/// The input is UTF-8 or UTF-16 with a BOM, or, with the `legacy-formats`
/// feature, Shift_JIS or the encoding named in `options.encoding`. Returns
/// the number of rows.
pub fn delimited_to_xlsx(source: &str, dest: &str, options: &TextOptions) -> Result<usize, String> {
    let bytes = std::fs::read(source).map_err(|e| format!("{source}: {e}"))?;
    check_encoding_label(options.encoding.as_deref())?;
    let label = options.encoding.as_deref().map(encoding_alias);
    let text = reader::decode_text(source, &bytes, label).map_err(|e| {
        if options.encoding.is_none() {
            format!(
                "{e}; name the encoding with --encoding (windows-1250, windows-1252, gbk, \
                 big5, euc-kr, ...)"
            )
        } else {
            e
        }
    })?;
    let rows = parse_delimited(&text, options.delimiter);
    let width = rows.iter().map(Vec::len).max().unwrap_or(0);
    let mut writer = XlsxStreamWriter::create(dest)?;
    let mut cells: Vec<Variant> = Vec::with_capacity(width);
    for row in &rows {
        cells.clear();
        cells.extend(
            row.iter().map(|f| {
                convert_field_with(f, options.convert, options.decimal, options.thousands)
            }),
        );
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
    check_encoding_label(options.encoding.as_deref())?;
    let mut bytes = Vec::with_capacity(text.len() + 3);
    match options.encoding.as_deref() {
        Some(label) if !is_utf8_label(label) => bytes = encode_text(dest, &text, label)?,
        _ => {
            if options.bom {
                bytes.extend_from_slice("\u{feff}".as_bytes());
            }
            bytes.extend_from_slice(text.as_bytes());
        }
    }
    crate::save::replace_output(dest, &bytes).map_err(|e| format!("{dest}: {e}"))?;
    Ok(rows)
}

/// Windows code-page names for the WHATWG labels `encoding_rs` knows.
fn encoding_alias(label: &str) -> &str {
    match label.trim().to_ascii_lowercase().as_str() {
        "cp932" | "ms932" | "sjis" => "shift_jis",
        "cp936" | "ms936" => "gbk",
        "cp949" | "ms949" | "uhc" => "euc-kr",
        "cp950" | "ms950" => "big5",
        "cp1250" | "ms1250" => "windows-1250",
        "cp1251" | "ms1251" => "windows-1251",
        "cp1252" | "ms1252" => "windows-1252",
        "cp1253" | "ms1253" => "windows-1253",
        "cp1254" | "ms1254" => "windows-1254",
        "cp1257" | "ms1257" => "windows-1257",
        "utf-16" | "utf16" => "utf-16le",
        _ => label,
    }
}

fn is_utf8_label(label: &str) -> bool {
    matches!(
        label.trim().to_ascii_lowercase().as_str(),
        "utf-8" | "utf8" | "unicode-1-1-utf-8"
    )
}

#[cfg(feature = "legacy-formats")]
fn check_encoding_label(label: Option<&str>) -> Result<(), String> {
    match label {
        Some(label)
            if encoding_rs::Encoding::for_label(encoding_alias(label).trim().as_bytes())
                .is_none() =>
        {
            Err(format!("unknown encoding: {label}"))
        }
        _ => Ok(()),
    }
}

#[cfg(not(feature = "legacy-formats"))]
fn check_encoding_label(label: Option<&str>) -> Result<(), String> {
    match label {
        Some(label) if !is_utf8_label(label) => Err(format!(
            "encoding {label} needs elixcee built with the `legacy-formats` feature"
        )),
        _ => Ok(()),
    }
}

/// `text` in a legacy encoding. A character the encoding can't hold is an
/// error rather than a silent `?` or `&#...;`.
#[cfg(feature = "legacy-formats")]
fn encode_text(dest: &str, text: &str, label: &str) -> Result<Vec<u8>, String> {
    let encoding = encoding_rs::Encoding::for_label(encoding_alias(label).trim().as_bytes())
        .ok_or_else(|| format!("unknown encoding: {label}"))?;
    if encoding == encoding_rs::UTF_16LE || encoding == encoding_rs::UTF_16BE {
        let mut bytes = if encoding == encoding_rs::UTF_16LE {
            vec![0xFF, 0xFE]
        } else {
            vec![0xFE, 0xFF]
        };
        for unit in text.encode_utf16() {
            bytes.extend_from_slice(&if encoding == encoding_rs::UTF_16LE {
                unit.to_le_bytes()
            } else {
                unit.to_be_bytes()
            });
        }
        return Ok(bytes);
    }
    let mut encoder = encoding.new_encoder();
    let mut out = Vec::with_capacity(text.len());
    let mut rest = text;
    loop {
        let mut buffer = [0u8; 4096];
        let (result, read, written) =
            encoder.encode_from_utf8_without_replacement(rest, &mut buffer, true);
        out.extend_from_slice(&buffer[..written]);
        rest = &rest[read..];
        match result {
            encoding_rs::EncoderResult::InputEmpty => return Ok(out),
            encoding_rs::EncoderResult::OutputFull => {}
            encoding_rs::EncoderResult::Unmappable(c) => {
                return Err(format!(
                    "{dest}: {c:?} (U+{:04X}) can't be written in {}; use UTF-8",
                    c as u32,
                    encoding.name()
                ));
            }
        }
    }
}

#[cfg(not(feature = "legacy-formats"))]
fn encode_text(_dest: &str, _text: &str, label: &str) -> Result<Vec<u8>, String> {
    Err(format!(
        "encoding {label} needs elixcee built with the `legacy-formats` feature"
    ))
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
    let extent = ws
        .cells
        .keys()
        .fold((0, 0), |(rows, cols), &(r, c)| (rows.max(r), cols.max(c)));
    Ok(render_sheet(
        extent,
        |position| ws.cells.get(&position),
        &ws.cell_number_formats,
        options.delimiter,
        options.decimal,
    ))
}

pub(crate) fn render_sheet<'a>(
    (rows, cols): (u32, u32),
    cell: impl Fn((u32, u32)) -> Option<&'a SheetCell>,
    formats: &HashMap<(u32, u32), String>,
    delimiter: char,
    decimal: char,
) -> String {
    let mut out = String::new();
    let mut fields: Vec<String> = Vec::with_capacity(cols as usize);
    for r in 1..=rows {
        fields.clear();
        for c in 1..=cols {
            fields.push(match cell((r, c)) {
                None => String::new(),
                Some(cell) => format_cell(cell, formats.get(&(r, c)).map(String::as_str), decimal),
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

fn format_cell(cell: &SheetCell, number_format: Option<&str>, decimal: char) -> String {
    match cell {
        SheetCell::Str(s) => s.clone().into(),
        SheetCell::Bool(true) => "TRUE".to_string(),
        SheetCell::Bool(false) => "FALSE".to_string(),
        SheetCell::Error(e) => e.as_str().to_string(),
        SheetCell::Integer(i) => match number_format.filter(|f| is_date_format(f)) {
            Some(code) => format_date(*i as f64, code).unwrap_or_else(|| i.to_string()),
            None => i.to_string(),
        },
        SheetCell::Float(f) => match number_format.filter(|f| is_date_format(f)) {
            Some(code) => format_date(*f, code).unwrap_or_else(|| format_float(*f, decimal)),
            None => format_float(*f, decimal),
        },
    }
}

fn format_float(value: f64, decimal: char) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else if decimal == '.' {
        format!("{value}")
    } else {
        format!("{value}").replace('.', decimal.encode_utf8(&mut [0; 4]))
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

pub(crate) fn is_date_format(code: &str) -> bool {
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

    fn temp_path(name: &str) -> String {
        let directory =
            std::env::temp_dir().join(format!("elixcee-delimited-{}", std::process::id()));
        std::fs::create_dir_all(&directory).unwrap();
        directory.join(name).to_string_lossy().into_owned()
    }

    fn first_cells(path: &str) -> (String, String) {
        let sheets = reader::read_workbook(path).unwrap();
        let text = |r: u32, c: u32| match sheets[0].cells.get(&(r, c)) {
            Some(SheetCell::Str(s)) => s.clone(),
            other => format!("{other:?}").into(),
        };
        (text(1, 1).into(), text(2, 1).into())
    }

    #[test]
    fn utf16_with_bom_is_read_without_legacy_formats() {
        let source = temp_path("u16.csv");
        let mut bytes = vec![0xFF, 0xFE];
        for unit in "氏名,金額\r\n山田,1\r\n".encode_utf16() {
            bytes.extend_from_slice(&unit.to_le_bytes());
        }
        std::fs::write(&source, bytes).unwrap();
        let dest = temp_path("u16.xlsx");
        delimited_to_xlsx(&source, &dest, &TextOptions::default()).unwrap();
        assert_eq!(first_cells(&dest), ("氏名".into(), "山田".into()));
    }

    #[cfg(feature = "legacy-formats")]
    #[test]
    fn legacy_format_cjk_encodings_read_and_write() {
        let (sjis, _, _) =
            encoding_rs::SHIFT_JIS.encode("氏名,金額\r\n山田太郎,1000\r\nｶﾀｶﾅ,2\r\n");
        let source = temp_path("sjis.csv");
        std::fs::write(&source, &sjis).unwrap();
        let dest = temp_path("sjis.xlsx");
        // No encoding given: not UTF-8, so Shift_JIS.
        assert_eq!(
            delimited_to_xlsx(&source, &dest, &TextOptions::default()).unwrap(),
            3
        );
        assert_eq!(first_cells(&dest), ("氏名".into(), "山田太郎".into()));

        // Writing back in Shift_JIS (cp932 is accepted as a name) gives the same bytes.
        let back = temp_path("back.csv");
        let options = TextOptions {
            encoding: Some("cp932".into()),
            ..TextOptions::default()
        };
        xlsx_to_delimited(&dest, &back, None, &options).unwrap();
        assert_eq!(std::fs::read(&back).unwrap(), sjis.into_owned());

        for (label, encoding, text) in [
            ("gbk", encoding_rs::GBK, "姓名\t金额\r\n张伟\t1\r\n"),
            ("big5", encoding_rs::BIG5, "姓名\t金額\r\n張偉\t1\r\n"),
            ("euc-kr", encoding_rs::EUC_KR, "이름\t금액\r\n김철수\t1\r\n"),
        ] {
            let source = temp_path(&format!("{label}.tsv"));
            std::fs::write(&source, encoding.encode(text).0).unwrap();
            let dest = temp_path(&format!("{label}.xlsx"));
            let options = TextOptions {
                delimiter: '\t',
                encoding: Some(label.into()),
                ..TextOptions::default()
            };
            delimited_to_xlsx(&source, &dest, &options).unwrap();
            let expected = text.split(['\t', '\r']).next().unwrap().to_string();
            assert_eq!(first_cells(&dest).0, expected, "{label}");
        }

        // A character Shift_JIS can't hold is an error, not a silent `?`.
        let korean = temp_path("euc-kr.xlsx");
        let err = xlsx_to_delimited(
            &korean,
            &temp_path("ko.csv"),
            None,
            &TextOptions {
                encoding: Some("shift_jis".into()),
                ..TextOptions::default()
            },
        )
        .unwrap_err();
        assert!(err.contains("can't be written in Shift_JIS"), "{err}");
        assert!(
            delimited_to_xlsx(
                &source,
                &dest,
                &TextOptions {
                    encoding: Some("no-such".into()),
                    ..TextOptions::default()
                }
            )
            .unwrap_err()
            .contains("unknown encoding")
        );
    }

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
        assert_eq!(format_float(3.0, '.'), "3");
        assert_eq!(format_float(2.5, '.'), "2.5");
    }

    #[test]
    fn european_decimal_and_thousands_separators() {
        let eu =
            |text: &str, thousands: Option<char>| convert_field_with(text, true, ',', thousands);
        assert_eq!(eu("3,5", None), Variant::Float(3.5));
        assert_eq!(eu("-0,25", None), Variant::Float(-0.25));
        assert_eq!(eu("12", None), Variant::Integer(12));
        assert_eq!(eu("1 234,5", Some(' ')), Variant::Float(1234.5));
        assert_eq!(
            eu("1\u{a0}234\u{a0}567", Some(' ')),
            Variant::Integer(1_234_567)
        );
        assert_eq!(eu("1\u{202f}234,5", Some(' ')), Variant::Float(1234.5));
        assert_eq!(eu("1.234,5", Some('.')), Variant::Float(1234.5));
        for text in [
            "1.5", "1.23", "12.34,5", "1 23", "1234 567", "007", "3,", ",5", "1,2,3", "1e5",
        ] {
            assert!(matches!(eu(text, Some('.')), Variant::Str(_)), "{text}");
        }
        assert!(matches!(eu("1.5", None), Variant::Str(_)));
        assert_eq!(
            convert_field_with("1'234.5", true, '.', Some('\'')),
            Variant::Float(1234.5)
        );
        assert_eq!(
            convert_field_with("1,234.5", true, '.', Some(',')),
            Variant::Float(1234.5)
        );
        assert!(matches!(
            convert_field_with("3,5", false, ',', None),
            Variant::Str(_)
        ));
        assert_eq!(format_float(-2.5, ','), "-2,5");
        assert_eq!(format_float(3.0, ','), "3");

        // Round trip: a German/Hungarian Excel CSV (semicolons, decimal comma).
        let source = temp_path("eu.csv");
        std::fs::write(&source, "Név;Összeg\r\nŐrs Ű;1 234,5\r\nkód;007\r\n").unwrap();
        let dest = temp_path("eu.xlsx");
        let options = TextOptions {
            delimiter: ';',
            decimal: ',',
            thousands: Some(' '),
            ..TextOptions::default()
        };
        delimited_to_xlsx(&source, &dest, &options).unwrap();
        let sheets = reader::read_workbook(&dest).unwrap();
        assert!(matches!(sheets[0].cells.get(&(2, 2)), Some(SheetCell::Float(v)) if *v == 1234.5));
        assert!(matches!(sheets[0].cells.get(&(3, 2)), Some(SheetCell::Str(s)) if s == "007"));
        let back = temp_path("eu-back.csv");
        xlsx_to_delimited(&dest, &back, None, &options).unwrap();
        assert_eq!(
            std::fs::read_to_string(&back).unwrap(),
            "Név;Összeg\r\nŐrs Ű;1234,5\r\nkód;007\r\n"
        );
    }

    #[cfg(feature = "legacy-formats")]
    #[test]
    fn legacy_format_european_code_pages() {
        for (label, encoding, text) in [
            (
                "windows-1250",
                encoding_rs::WINDOWS_1250,
                "Név;Összeg\r\nŐrs Űrge;1,5\r\n",
            ),
            (
                "cp1250",
                encoding_rs::WINDOWS_1250,
                "Jméno;Částka\r\nŘehoř Žák;2,5\r\n",
            ),
            (
                "cp1252",
                encoding_rs::WINDOWS_1252,
                "Name;Größe\r\nFrançois Müller;3,5\r\n",
            ),
            (
                "cp1251",
                encoding_rs::WINDOWS_1251,
                "Имя;Сумма\r\nЁжиков;4,5\r\n",
            ),
            (
                "iso-8859-2",
                encoding_rs::ISO_8859_2,
                "Név;Összeg\r\nŐrs;5,5\r\n",
            ),
        ] {
            let (bytes, _, errors) = encoding.encode(text);
            assert!(!errors, "{label}");
            let source = temp_path(&format!("{label}.csv"));
            std::fs::write(&source, &bytes).unwrap();
            let dest = temp_path(&format!("{label}.xlsx"));
            let options = TextOptions {
                delimiter: ';',
                decimal: ',',
                encoding: Some(label.into()),
                ..TextOptions::default()
            };
            delimited_to_xlsx(&source, &dest, &options).unwrap();
            let expected = text
                .split(['\r', '\n'])
                .nth(2)
                .unwrap()
                .split(';')
                .next()
                .unwrap();
            assert_eq!(first_cells(&dest).1, expected, "{label}");
            // Writing back in the same code page gives the same bytes.
            let back = temp_path(&format!("{label}-back.csv"));
            xlsx_to_delimited(&dest, &back, None, &options).unwrap();
            assert_eq!(std::fs::read(&back).unwrap(), bytes.into_owned(), "{label}");
        }
        // Without a label, a Windows-1250 file is not guessed; the error names the option.
        let source = temp_path("guess.csv");
        std::fs::write(&source, encoding_rs::WINDOWS_1250.encode("Őrs;Űr\r\n").0).unwrap();
        let err = delimited_to_xlsx(&source, &temp_path("guess.xlsx"), &TextOptions::default());
        if let Err(err) = err {
            assert!(err.contains("windows-1250"), "{err}");
        }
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
        assert_eq!(format_cell(&SheetCell::Bool(true), None, '.'), "TRUE");
        assert_eq!(format_cell(&SheetCell::Bool(false), None, '.'), "FALSE");
        assert_eq!(
            format_cell(&SheetCell::Error(crate::vm::ExcelError::DivZero), None, '.'),
            "#DIV/0!"
        );
        assert_eq!(
            format_cell(&SheetCell::Integer(45000), Some("yyyy-mm-dd"), '.'),
            "2023-03-15"
        );
        assert_eq!(
            format_cell(&SheetCell::Integer(-1), Some("yyyy-mm-dd"), '.'),
            "-1"
        );
        assert_eq!(
            format_cell(&SheetCell::Float(0.5), Some("hh:mm"), '.'),
            "12:00:00"
        );
        assert_eq!(format_cell(&SheetCell::Float(-2.0), Some("d/m"), '.'), "-2");
        assert_eq!(
            format_cell(&SheetCell::Float(1.5), Some("General"), '.'),
            "1.5"
        );
        assert_eq!(
            format_cell(
                &SheetCell::Float(45000.25),
                Some("[$-409]d \"day\" h\\h"),
                '.'
            ),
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
        assert_eq!(
            render_sheet((2, 1), |p| cells.get(&p), &HashMap::new(), ',', '.'),
            "\"\"\r\nx\r\n"
        );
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
        assert!(delimited_to_xlsx("/nonexistent/x.csv", xlsx, &options).is_err());
        assert!(xlsx_to_delimited(xlsx, "/nonexistent/dir/x.csv", None, &options).is_err());
        std::fs::remove_dir_all(&dir).ok();
    }
}
