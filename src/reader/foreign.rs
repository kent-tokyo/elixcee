//! What a workbook file really is, judged from its first bytes rather than
//! its extension, and readers for the formats web systems often save under
//! an `.xls` name: an HTML table, SpreadsheetML 2003 XML, and CSV/TSV text.
//!
//! Files that can't be read get an error naming what they are: a
//! password-protected (encrypted) workbook, an Excel 2.x–4.0 worksheet, or a
//! ZIP or OLE file that holds no workbook.

use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek};

use super::{
    Ev, ReadBudget, ReadOptions, SheetCell, WorkbookSheet, XmlIter, attr_get, num_to_cell,
    ods_date_serial, validate_sheet_model_within, validate_xml_budget_within, xml_unescape_cow,
};

/// What a file holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SourceFormat {
    /// An Office Open XML package (`xl/workbook.xml`).
    Xlsx,
    /// An OpenDocument spreadsheet (`content.xml`).
    Ods,
    /// A flat (single XML file) OpenDocument spreadsheet.
    FlatOds,
    /// A binary Office Open XML package (`xl/workbook.bin`).
    Xlsb,
    /// An Excel 97–2003 OLE compound file with a `Workbook`/`Book` stream.
    Xls,
    /// An Apple Numbers document (`Index/*.iwa`).
    Numbers,
    /// A MIME web archive (`.mht`).
    Mhtml,
    /// Gnumeric XML, gzip-compressed or not.
    Gnumeric,
    Html,
    SpreadsheetMl,
    /// Delimited text (CSV/TSV).
    Text,
}

pub(crate) const ZIP_MAGIC: [&[u8]; 3] = [b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08"];
const OLE_MAGIC: &[u8] = &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const SNIFF_BYTES: usize = 8 * 1024;

/// The error for a workbook protected with a password to open.
pub(crate) fn encrypted_workbook_error(path: &str) -> String {
    format!(
        "{path}: the workbook is password-protected (encrypted); elixcee cannot decrypt it. \
         Remove the password in Excel (File > Info > Protect Workbook > Encrypt with Password) \
         and save it again"
    )
}

/// Whether `path` starts like a ZIP archive.
pub(crate) fn starts_like_zip(path: &str) -> Result<bool, String> {
    let head = read_head(path, 4)?;
    Ok(ZIP_MAGIC.iter().any(|magic| head.starts_with(magic)))
}

/// For readers that only accept OOXML packages: `Ok(())` for a ZIP file,
/// otherwise the error naming what the file is.
#[cfg(not(target_family = "wasm"))]
pub(crate) fn require_zip_package(path: &str) -> Result<(), String> {
    if starts_like_zip(path)? {
        return Ok(());
    }
    match detect(path)? {
        SourceFormat::Xlsx | SourceFormat::Ods | SourceFormat::Xlsb => Ok(()),
        other => Err(format!(
            "{path} is not an Office Open XML package: it is {}",
            describe(other)
        )),
    }
}

#[cfg(not(target_family = "wasm"))]
fn describe(format: SourceFormat) -> &'static str {
    match format {
        SourceFormat::Xlsx => "an .xlsx workbook",
        SourceFormat::Ods => "an OpenDocument (.ods) spreadsheet",
        SourceFormat::FlatOds => "a flat OpenDocument (.fods) spreadsheet",
        SourceFormat::Xlsb => "a binary (.xlsb) workbook",
        SourceFormat::Xls => "an Excel 97-2003 (.xls) workbook",
        SourceFormat::Numbers => "an Apple Numbers document",
        SourceFormat::Mhtml => "a web archive (.mht)",
        SourceFormat::Gnumeric => "a Gnumeric workbook",
        SourceFormat::Html => "an HTML table",
        SourceFormat::SpreadsheetMl => "an XML Spreadsheet 2003 file",
        SourceFormat::Text => "a delimited text (CSV/TSV) file",
    }
}

fn read_head(path: &str, len: usize) -> Result<Vec<u8>, String> {
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut head = Vec::with_capacity(len);
    file.take(len as u64)
        .read_to_end(&mut head)
        .map_err(|e| e.to_string())?;
    Ok(head)
}

/// Judge the format of `path` from its content.
pub(crate) fn detect(path: &str) -> Result<SourceFormat, String> {
    let head = read_head(path, SNIFF_BYTES)?;
    if head.is_empty() {
        return Err(format!("{path}: the file is empty"));
    }
    if ZIP_MAGIC.iter().any(|magic| head.starts_with(magic)) {
        let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
        let archive = zip::ZipArchive::new(file).map_err(|e| format!("{path}: {e}"))?;
        return zip_format(&archive).ok_or_else(|| {
            format!(
                "{path} is a ZIP archive but not a spreadsheet package \
                 (it has no xl/workbook.xml, xl/workbook.bin or content.xml)"
            )
        });
    }
    if head.starts_with(OLE_MAGIC) {
        return ole_format(path);
    }
    // BIFF2-4 files are a bare record stream starting with a BOF record
    // (0x0009, 0x0209 or 0x0409) whose length is 4..=16 bytes.
    if head.len() >= 4
        && matches!(
            (head[0], head[1]),
            (0x09, 0x00) | (0x09, 0x02) | (0x09, 0x04)
        )
        && head[3] == 0
        && (4..=16).contains(&head[2])
    {
        return Err(format!(
            "{path} is an Excel 2.x-4.0 worksheet (BIFF2-4), which elixcee does not read; \
             open it in Excel and save it as .xlsx"
        ));
    }
    if head.starts_with(&[0x1F, 0x8B]) {
        return Ok(SourceFormat::Gnumeric);
    }
    let text = decode_head(&head);
    let lower = text.trim_start().to_ascii_lowercase();
    if lower.starts_with("mime-version:")
        || lower.starts_with("content-type:") && lower.contains("multipart/related")
    {
        return Ok(SourceFormat::Mhtml);
    }
    if lower.starts_with("<?xml") && lower.contains("<gnm:workbook") {
        return Ok(SourceFormat::Gnumeric);
    }
    if lower.starts_with("<?xml") || lower.starts_with("<workbook") {
        if lower.contains("<office:document")
            && lower.contains("application/vnd.oasis.opendocument.spreadsheet")
        {
            return Ok(SourceFormat::FlatOds);
        }
        if lower.contains("urn:schemas-microsoft-com:office:spreadsheet") {
            return Ok(SourceFormat::SpreadsheetMl);
        }
        if lower.contains("<html") || lower.contains("<table") {
            return Ok(SourceFormat::Html);
        }
        return Err(format!(
            "{path} is an XML file but not an XML Spreadsheet 2003 workbook"
        ));
    }
    if lower.starts_with("<!doctype html")
        || lower.starts_with("<html")
        || lower.starts_with("<table")
        || lower.starts_with("<!--") && (lower.contains("<html") || lower.contains("<table"))
        || lower.starts_with("<meta")
        || lower.starts_with("<head")
        || lower.starts_with("<body")
        || lower.starts_with("<style")
    {
        return Ok(SourceFormat::Html);
    }
    let binary = head
        .iter()
        .filter(|&&b| b == 0 || (b < 0x20 && !matches!(b, b'\t' | b'\n' | b'\r' | 0x0C)))
        .count();
    if binary == 0 || has_utf16_bom(&head) {
        return Ok(SourceFormat::Text);
    }
    Err(format!(
        "{path}: unrecognised file content (not .xlsx, .xlsm, .xls, .xlsb, .ods, HTML, \
         XML Spreadsheet 2003 or CSV)"
    ))
}

fn zip_format<R: Read + Seek>(archive: &zip::ZipArchive<R>) -> Option<SourceFormat> {
    let mut format = None;
    for name in archive.file_names().filter_map(Result::ok) {
        if name.eq_ignore_ascii_case("xl/workbook.xml") {
            return Some(SourceFormat::Xlsx);
        }
        if name.eq_ignore_ascii_case("xl/workbook.bin") {
            format = Some(SourceFormat::Xlsb);
        } else if name == "content.xml" && format.is_none() {
            format = Some(SourceFormat::Ods);
        } else if (name == "Index/Document.iwa" || name.ends_with("Index.zip")) && format.is_none()
        {
            format = Some(SourceFormat::Numbers);
        }
    }
    format
}

/// Classify an OLE compound file by the names of its streams.
fn ole_format(path: &str) -> Result<SourceFormat, String> {
    let names = ole_stream_names(path)?;
    let has = |wanted: &str| names.iter().any(|name| name.eq_ignore_ascii_case(wanted));
    if has("EncryptedPackage") || has("EncryptionInfo") {
        return Err(encrypted_workbook_error(path));
    }
    if has("Workbook") || has("Book") {
        return Ok(SourceFormat::Xls);
    }
    Err(format!(
        "{path} is an OLE compound file without a Workbook stream \
         (not an Excel 97-2003 workbook; perhaps a Word or other Office document)"
    ))
}

/// Names in an OLE compound file's directory. Directory entries are 128
/// bytes and sector-aligned, so each starts at a multiple of 128: a UTF-16LE
/// name of up to 31 characters, then its byte length (with the terminator)
/// at offset 64 and the entry type (1 storage, 2 stream, 5 root) at 66.
fn ole_stream_names(path: &str) -> Result<Vec<String>, String> {
    let bytes = std::fs::read(path).map_err(|e| e.to_string())?;
    let mut names = Vec::new();
    for entry in bytes.as_chunks::<128>().0.iter().skip(4) {
        let name_len = u16::from_le_bytes([entry[64], entry[65]]) as usize;
        if !(4..=64).contains(&name_len)
            || !name_len.is_multiple_of(2)
            || !matches!(entry[66], 1 | 2 | 5)
        {
            continue;
        }
        let units: Vec<u16> = entry[..name_len - 2]
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes(*pair))
            .collect();
        if entry[name_len - 2..name_len] != [0, 0] || units.contains(&0) {
            continue;
        }
        if let Ok(name) = String::from_utf16(&units) {
            names.push(name);
        }
    }
    Ok(names)
}

fn has_utf16_bom(bytes: &[u8]) -> bool {
    bytes.starts_with(&[0xFF, 0xFE]) || bytes.starts_with(&[0xFE, 0xFF])
}

/// The start of a text file, decoded leniently, only to look at its markup.
pub(super) fn decode_head(head: &[u8]) -> String {
    if has_utf16_bom(head) {
        return decode_utf16(head).unwrap_or_default();
    }
    String::from_utf8_lossy(head.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(head)).into_owned()
}

fn decode_utf16(bytes: &[u8]) -> Option<String> {
    let little = bytes.starts_with(&[0xFF, 0xFE]);
    let units = bytes[2..].as_chunks::<2>().0.iter().map(|pair| {
        if little {
            u16::from_le_bytes(*pair)
        } else {
            u16::from_be_bytes(*pair)
        }
    });
    char::decode_utf16(units)
        .map(|c| c.ok())
        .collect::<Option<String>>()
}

/// Decode a whole text file: a UTF-8 or UTF-16 BOM wins, then valid UTF-8,
/// then the declared `charset` (HTML/XML) or, failing that, Shift_JIS
/// (CP932), the usual encoding of Japanese CSV exports.
pub(crate) fn decode_text(
    path: &str,
    bytes: &[u8],
    declared: Option<&str>,
) -> Result<String, String> {
    if has_utf16_bom(bytes) {
        return decode_utf16(bytes).ok_or_else(|| format!("{path}: invalid UTF-16 text"));
    }
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    if let Ok(text) = std::str::from_utf8(bytes) {
        return Ok(text.to_string());
    }
    decode_legacy_text(path, bytes, declared)
}

#[cfg(feature = "legacy-formats")]
fn decode_legacy_text(path: &str, bytes: &[u8], declared: Option<&str>) -> Result<String, String> {
    let encoding = declared
        .and_then(|label| encoding_rs::Encoding::for_label(label.trim().as_bytes()))
        .filter(|encoding| *encoding != encoding_rs::UTF_8)
        .unwrap_or(encoding_rs::SHIFT_JIS);
    let (text, _, had_errors) = encoding.decode(bytes);
    if had_errors {
        return Err(format!(
            "{path}: text is neither UTF-8 nor {} (give the file a UTF-8 encoding)",
            encoding.name()
        ));
    }
    Ok(text.into_owned())
}

#[cfg(not(feature = "legacy-formats"))]
fn decode_legacy_text(path: &str, _bytes: &[u8], declared: Option<&str>) -> Result<String, String> {
    Err(format!(
        "{path}: text is not UTF-8 ({}); decoding it needs elixcee built with the \
         `legacy-formats` feature",
        declared.unwrap_or("probably Shift_JIS")
    ))
}

pub(super) fn read_all(path: &str, budget: &mut ReadBudget) -> Result<Vec<u8>, String> {
    let size = std::fs::metadata(path).map_err(|e| e.to_string())?.len();
    if size > budget.limits.max_zip_total_bytes {
        return Err(format!(
            "{path} is too large ({size} bytes; maximum is {})",
            budget.limits.max_zip_total_bytes
        ));
    }
    budget.charge(size, path)?;
    std::fs::read(path).map_err(|e| e.to_string())
}

/// A sheet holding only values (and merges/number formats).
pub(super) fn plain_sheet(
    name: String,
    cells: HashMap<(u32, u32), SheetCell>,
    merged_ranges: Vec<((u32, u32), (u32, u32))>,
    cell_number_formats: HashMap<(u32, u32), String>,
) -> WorkbookSheet {
    WorkbookSheet {
        name,
        cells,
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges,
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats,
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }
}

/// The sheet name for a single-sheet text or HTML file: its file stem, cut
/// to Excel's 31 characters and without the characters Excel forbids.
pub(super) fn sheet_name_from_path(path: &str) -> String {
    let stem = std::path::Path::new(path)
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or("Sheet1");
    let name: String = stem
        .chars()
        .filter(|c| !matches!(c, ':' | '\\' | '/' | '?' | '*' | '[' | ']'))
        .take(31)
        .collect();
    if name.trim().is_empty() {
        "Sheet1".to_string()
    } else {
        name
    }
}

/// A text value as Excel types it on import: a plain number (not one with
/// a leading zero such as a code `00123`), TRUE/FALSE, or text.
pub(super) fn typed_text_cell(text: &str) -> Option<SheetCell> {
    let trimmed = text.trim();
    if trimmed.is_empty() {
        return None;
    }
    if trimmed.eq_ignore_ascii_case("true") {
        return Some(SheetCell::Bool(true));
    }
    if trimmed.eq_ignore_ascii_case("false") {
        return Some(SheetCell::Bool(false));
    }
    let digits = trimmed.trim_start_matches(['-', '+']);
    let leading_zero = digits.len() > 1 && digits.starts_with('0') && !digits[1..].starts_with('.');
    let numeric = trimmed
        .bytes()
        .all(|b| b.is_ascii_digit() || matches!(b, b'.' | b'-' | b'+' | b'e' | b'E'))
        && trimmed.bytes().any(|b| b.is_ascii_digit());
    if numeric
        && !leading_zero
        && let Ok(value) = trimmed.parse::<f64>()
        && value.is_finite()
    {
        return Some(num_to_cell(value));
    }
    Some(SheetCell::Str(text.to_string().into()))
}

fn check_cells(
    name: &str,
    cells: &HashMap<(u32, u32), SheetCell>,
    budget: &ReadBudget,
) -> Result<(), String> {
    validate_sheet_model_within(name, cells.len(), 0, &budget.limits)
}

// ── CSV / TSV ────────────────────────────────────────────────────────────────

/// A CSV/TSV/TXT file opened under its own name: `.tsv`/`.tab` are
/// tab-separated, and values are typed as `elixcee convert` types them.
pub(crate) fn read_delimited(
    path: &str,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let tab = std::path::Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("tsv") || e.eq_ignore_ascii_case("tab"));
    read_text_with(path, options, tab.then_some('\t'), file_field_cell)
}

#[cfg(not(target_family = "wasm"))]
fn file_field_cell(text: &str) -> Option<SheetCell> {
    use crate::types::Variant;
    match crate::delimited::convert_field(text, true) {
        Variant::Empty | Variant::Null => None,
        Variant::Integer(n) => Some(SheetCell::Integer(n)),
        Variant::Float(f) => Some(SheetCell::Float(f)),
        Variant::Boolean(b) => Some(SheetCell::Bool(b)),
        Variant::Str(s) => (!s.is_empty()).then_some(SheetCell::Str(s)),
        _ => Some(SheetCell::Str(text.to_string().into())),
    }
}

#[cfg(target_family = "wasm")]
fn file_field_cell(text: &str) -> Option<SheetCell> {
    typed_text_cell(text)
}

/// Delimited text saved under another format's name (`.xls` and the like).
pub(crate) fn read_text(path: &str, options: &ReadOptions) -> Result<Vec<WorkbookSheet>, String> {
    read_text_with(path, options, None, typed_text_cell)
}

fn read_text_with(
    path: &str,
    options: &ReadOptions,
    delimiter: Option<char>,
    typed: fn(&str) -> Option<SheetCell>,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let bytes = read_all(path, &mut budget)?;
    let text = decode_text(path, &bytes, None)?;
    let delimiter = delimiter.unwrap_or_else(|| guess_delimiter(&text));
    let mut cells = HashMap::new();
    let (mut row, mut col) = (1u32, 1u32);
    let mut field = String::new();
    let mut chars = text.chars().peekable();
    let mut quoted = false;
    let mut at_field_start = true;
    let push = |cells: &mut HashMap<(u32, u32), SheetCell>,
                row: u32,
                col: u32,
                field: &mut String,
                quoted_field: bool| {
        let value = std::mem::take(field);
        let cell = if quoted_field {
            (!value.is_empty()).then_some(SheetCell::Str(value.into()))
        } else {
            typed(&value)
        };
        if let Some(cell) = cell {
            cells.insert((row, col), cell);
        }
    };
    let mut field_was_quoted = false;
    while let Some(c) = chars.next() {
        if quoted {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    quoted = false;
                }
            } else {
                field.push(c);
            }
            continue;
        }
        match c {
            '"' if at_field_start => {
                quoted = true;
                field_was_quoted = true;
                at_field_start = false;
            }
            c if c == delimiter => {
                push(&mut cells, row, col, &mut field, field_was_quoted);
                col += 1;
                at_field_start = true;
                field_was_quoted = false;
            }
            '\r' | '\n' => {
                if c == '\r' && chars.peek() == Some(&'\n') {
                    chars.next();
                }
                push(&mut cells, row, col, &mut field, field_was_quoted);
                row += 1;
                col = 1;
                at_field_start = true;
                field_was_quoted = false;
                if row.is_multiple_of(4096) {
                    budget.check()?;
                }
                if row.is_multiple_of(1024) {
                    validate_sheet_model_within(path, cells.len(), 0, &budget.limits)?;
                }
            }
            c => {
                field.push(c);
                at_field_start = false;
            }
        }
    }
    push(&mut cells, row, col, &mut field, field_was_quoted);
    let name = sheet_name_from_path(path);
    check_cells(&name, &cells, &budget)?;
    Ok(vec![plain_sheet(name, cells, Vec::new(), HashMap::new())])
}

/// Tab if the first line has one, else whichever of `,` and `;` it has more of.
fn guess_delimiter(text: &str) -> char {
    let first = text.lines().next().unwrap_or("");
    let count = |d: char| first.chars().filter(|&c| c == d).count();
    if count('\t') > 0 {
        '\t'
    } else if count(';') > count(',') {
        ';'
    } else {
        ','
    }
}

// ── HTML table ───────────────────────────────────────────────────────────────

pub(crate) fn read_html(path: &str, options: &ReadOptions) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let bytes = read_all(path, &mut budget)?;
    let declared = html_charset(&decode_head(&bytes[..bytes.len().min(SNIFF_BYTES)]));
    let text = decode_text(path, &bytes, declared.as_deref())?;
    let (cells, merges) = parse_html_tables(&text, &budget)?;
    let name = sheet_name_from_path(path);
    check_cells(&name, &cells, &budget)?;
    Ok(vec![plain_sheet(name, cells, merges, HashMap::new())])
}

/// `<meta charset="...">` or `content="text/html; charset=..."`.
pub(super) fn html_charset(head: &str) -> Option<String> {
    let lower = head.to_ascii_lowercase();
    let at = lower.find("charset=")? + "charset=".len();
    let rest = &head[at..];
    let rest = rest.trim_start_matches(['"', '\'']);
    let end = rest
        .find(|c: char| matches!(c, '"' | '\'' | ';' | '>' | '/') || c.is_whitespace())
        .unwrap_or(rest.len());
    let label = rest[..end].trim();
    (!label.is_empty()).then(|| label.to_string())
}

/// The `<td>`/`<th>` being read.
struct OpenCell {
    position: (u32, u32),
    span: (u32, u32),
    text_format: bool,
    /// `white-space: pre`: spaces and line breaks are part of the value.
    preformatted: bool,
    x_num: Option<String>,
    text: String,
}

/// Every `<tr>` of the document's tables, one after another on one sheet,
/// as Excel lays them out when it opens an HTML file.
#[allow(clippy::type_complexity)]
pub(super) fn parse_html_tables(
    html: &str,
    budget: &ReadBudget,
) -> Result<
    (
        HashMap<(u32, u32), SheetCell>,
        Vec<((u32, u32), (u32, u32))>,
    ),
    String,
> {
    let mut cells = HashMap::new();
    let mut merges = Vec::new();
    let mut occupied: HashSet<(u32, u32)> = HashSet::new();
    let mut row = 0u32;
    let mut col = 0u32;
    let mut in_row = false;
    // The open cell: position, spans, forced text, x:num value, text.
    let mut cell: Option<OpenCell> = None;
    let mut rest = html;
    let finish = |cell: &mut Option<OpenCell>,
                  cells: &mut HashMap<(u32, u32), SheetCell>,
                  merges: &mut Vec<((u32, u32), (u32, u32))>| {
        let Some(open) = cell.take() else {
            return;
        };
        let OpenCell {
            position: (r, c),
            span: (rows, cols),
            text_format,
            preformatted,
            x_num,
            text,
        } = open;
        // Most cells hold one run of text with nothing to collapse.
        let plain = text.bytes().all(|b| b.is_ascii_graphic());
        let text = if preformatted || plain {
            text
        } else {
            collapse_whitespace(&text)
        };
        let value = match x_num.and_then(|n| n.trim().parse::<f64>().ok()) {
            Some(number) => Some(num_to_cell(number)),
            None if text_format => (!text.is_empty()).then(|| SheetCell::Str(text.clone().into())),
            None => typed_text_cell(&if text.contains([',', '\u{a0}']) {
                Cow::Owned(text.replace(',', "").replace('\u{a0}', " "))
            } else {
                Cow::Borrowed(text.as_str())
            })
            .filter(|value| !matches!(value, SheetCell::Str(_)))
            .or_else(|| (!text.trim().is_empty()).then(|| SheetCell::Str(text.clone().into()))),
        };
        if let Some(value) = value {
            cells.insert((r, c), value);
        }
        if rows > 1 || cols > 1 {
            merges.push(((r, c), (r + rows - 1, c + cols - 1)));
        }
    };
    let mut tags = 0usize;
    while let Some(lt) = rest.find('<') {
        let text = &rest[..lt];
        if let Some(open) = cell.as_mut() {
            open.text.push_str(&decode_html_entities(text));
        }
        rest = &rest[lt..];
        tags += 1;
        if tags.is_multiple_of(4096) {
            budget.check()?;
        }
        if rest.starts_with("<!--") {
            rest = rest.find("-->").map_or("", |end| &rest[end + 3..]);
            continue;
        }
        let Some(gt) = rest.find('>') else { break };
        let tag = &rest[1..gt];
        rest = &rest[gt + 1..];
        let closing = tag.starts_with('/');
        let body = tag.trim_start_matches('/');
        let name_end = body
            .find(|c: char| c.is_whitespace() || c == '/')
            .unwrap_or(body.len());
        let name = &body[..name_end];
        let name = if name.bytes().any(|b| b.is_ascii_uppercase()) {
            Cow::Owned(name.to_ascii_lowercase())
        } else {
            Cow::Borrowed(name)
        };
        let attrs = &body[name_end..];
        match (&*name, closing) {
            ("script" | "style", false) => {
                let close = format!("</{name}");
                let lower = rest.to_ascii_lowercase();
                rest = lower.find(&close).map_or("", |end| &rest[end..]);
            }
            ("tr", false) => {
                finish(&mut cell, &mut cells, &mut merges);
                row += 1;
                col = 0;
                in_row = true;
            }
            ("tr", true) => {
                finish(&mut cell, &mut cells, &mut merges);
                in_row = false;
            }
            ("td" | "th", false) => {
                finish(&mut cell, &mut cells, &mut merges);
                if !in_row {
                    row += 1;
                    col = 0;
                    in_row = true;
                }
                col += 1;
                while occupied.contains(&(row, col)) {
                    col += 1;
                }
                let span = |name: &str| {
                    html_attr(attrs, name)
                        .and_then(|v| v.trim().parse::<u32>().ok())
                        .filter(|n| (1..=1000).contains(n))
                        .unwrap_or(1)
                };
                let (rows, cols) = (span("rowspan"), span("colspan"));
                for r in row..row + rows {
                    for c in col..col + cols {
                        if (r, c) != (row, col) {
                            occupied.insert((r, c));
                        }
                    }
                }
                let style = html_attr(attrs, "style").unwrap_or_default();
                let text_format = !style.is_empty()
                    && (style.contains("mso-number-format:\"\\@\"")
                        || style.contains("mso-number-format:'\\@'")
                        || style.contains("mso-number-format:\\@"));
                let x_num = html_attr(attrs, "x:num").filter(|v| !v.is_empty());
                cell = Some(OpenCell {
                    position: (row, col),
                    span: (rows, cols),
                    text_format,
                    preformatted: !style.is_empty()
                        && style.replace(' ', "").contains("white-space:pre"),
                    x_num,
                    text: String::new(),
                });
                col += cols - 1;
            }
            ("td" | "th", true) => finish(&mut cell, &mut cells, &mut merges),
            ("br", _) => {
                if let Some(open) = cell.as_mut() {
                    open.text.push('\n');
                }
            }
            ("table", _) => {
                finish(&mut cell, &mut cells, &mut merges);
                in_row = false;
            }
            _ => {}
        }
    }
    finish(&mut cell, &mut cells, &mut merges);
    Ok((cells, merges))
}

/// An attribute of an HTML start tag (`name="v"`, `name='v'` or `name=v`).
fn html_attr(attrs: &str, name: &str) -> Option<String> {
    if !attrs.contains('=') {
        return None;
    }
    let lower = attrs.to_ascii_lowercase();
    let mut from = 0;
    while let Some(found) = lower[from..].find(name) {
        let start = from + found;
        from = start + name.len();
        let before_ok = start == 0 || lower.as_bytes()[start - 1].is_ascii_whitespace();
        let after = lower[from..].trim_start();
        if !before_ok || !after.starts_with('=') {
            continue;
        }
        let value = attrs[attrs.len() - after.len() + 1..].trim_start();
        let (value, _) = match value.chars().next() {
            Some(q @ ('"' | '\'')) => {
                let body = &value[1..];
                let end = body.find(q).unwrap_or(body.len());
                (&body[..end], ())
            }
            _ => {
                let end = value
                    .find(|c: char| c.is_whitespace() || c == '>')
                    .unwrap_or(value.len());
                (&value[..end], ())
            }
        };
        return Some(decode_html_entities(value));
    }
    None
}

fn decode_html_entities(text: &str) -> String {
    if !text.contains('&') {
        return text.to_string();
    }
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(amp) = rest.find('&') {
        out.push_str(&rest[..amp]);
        rest = &rest[amp..];
        // By bytes: a multibyte character may straddle the 12-byte limit.
        let end = rest.bytes().take(12).position(|b| b == b';');
        let decoded = end.and_then(|end| {
            let entity = &rest[1..end];
            let c = match entity {
                "amp" => Some('&'),
                "lt" => Some('<'),
                "gt" => Some('>'),
                "quot" => Some('"'),
                "apos" => Some('\''),
                "nbsp" => Some('\u{a0}'),
                "yen" => Some('¥'),
                "copy" => Some('©'),
                _ => entity
                    .strip_prefix("#x")
                    .or_else(|| entity.strip_prefix("#X"))
                    .and_then(|hex| u32::from_str_radix(hex, 16).ok())
                    .or_else(|| entity.strip_prefix('#').and_then(|dec| dec.parse().ok()))
                    .and_then(char::from_u32),
            };
            c.map(|c| (c, end))
        });
        match decoded {
            Some((c, end)) => {
                out.push(c);
                rest = &rest[end + 1..];
            }
            None => {
                out.push('&');
                rest = &rest[1..];
            }
        }
    }
    out.push_str(rest);
    out
}

/// HTML whitespace collapsing: runs of spaces, tabs and newlines in the
/// source become one space; `<br>` newlines are kept.
fn collapse_whitespace(text: &str) -> String {
    let lines: Vec<String> = text
        .split('\n')
        .map(|line| line.split_whitespace().collect::<Vec<_>>().join(" "))
        .collect();
    let joined = lines.join("\n");
    joined
        .trim_matches(|c: char| c.is_whitespace() && c != '\u{a0}')
        .to_string()
}

// ── SpreadsheetML 2003 ───────────────────────────────────────────────────────

pub(crate) fn read_spreadsheetml(
    path: &str,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let bytes = read_all(path, &mut budget)?;
    let head = decode_head(&bytes[..bytes.len().min(SNIFF_BYTES)]);
    let declared = head
        .split_once("encoding=")
        .and_then(|(_, rest)| {
            rest.trim_start_matches(['"', '\''])
                .split(['"', '\''])
                .next()
        })
        .map(str::to_string);
    let xml = decode_text(path, &bytes, declared.as_deref())?;
    validate_xml_budget_within(path, &xml, &budget.limits)?;
    let sheets = parse_spreadsheetml(&xml);
    for sheet in &sheets {
        check_cells(&sheet.name, &sheet.cells, &budget)?;
    }
    if sheets.is_empty() {
        return Err(format!(
            "{path}: XML Spreadsheet 2003 file has no worksheets"
        ));
    }
    Ok(sheets)
}

fn parse_spreadsheetml(xml: &str) -> Vec<WorkbookSheet> {
    let mut sheets = Vec::new();
    // Style ids whose number format shows dates.
    let mut date_styles: HashSet<String> = HashSet::new();
    let mut style_id: Option<String> = None;
    let mut iter = XmlIter::new(xml);
    let mut current: Option<WorkbookSheet> = None;
    let (mut row, mut col) = (0u32, 0u32);
    let mut cell_style: Option<String> = None;
    let mut data_type = String::new();
    let mut data_text = String::new();
    let mut in_data = false;
    let mut cell_pos = (0u32, 0u32);
    while let Some(ev) = iter.next_ev() {
        match &ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                let self_close = matches!(ev, Ev::SelfClose(..));
                match local {
                    "Style" => style_id = attr_get(attrs, "ID").map(str::to_string),
                    "NumberFormat" => {
                        if let (Some(id), Some(format)) = (&style_id, attr_get(attrs, "Format"))
                            && spreadsheetml_format_is_date(format)
                        {
                            date_styles.insert(id.clone());
                        }
                    }
                    "Worksheet" => {
                        let name = attr_get(attrs, "Name").unwrap_or("Sheet1").to_string();
                        if let Some(sheet) = current.take() {
                            sheets.push(sheet);
                        }
                        current = Some(plain_sheet(
                            name,
                            HashMap::new(),
                            Vec::new(),
                            HashMap::new(),
                        ));
                        row = 0;
                    }
                    "Row" if current.is_some() => {
                        row = attr_get(attrs, "Index")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(row + 1);
                        col = 0;
                    }
                    "Cell" if current.is_some() => {
                        col = attr_get(attrs, "Index")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(col + 1);
                        cell_pos = (row.max(1), col);
                        cell_style = attr_get(attrs, "StyleID").map(str::to_string);
                        let across: u32 = attr_get(attrs, "MergeAcross")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(0);
                        let down: u32 = attr_get(attrs, "MergeDown")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(0);
                        if (across > 0 || down > 0)
                            && let Some(sheet) = current.as_mut()
                        {
                            sheet
                                .merged_ranges
                                .push((cell_pos, (cell_pos.0 + down, cell_pos.1 + across)));
                        }
                        col += across;
                    }
                    "Data" if current.is_some() && !self_close => {
                        in_data = true;
                        data_type = attr_get(attrs, "Type").unwrap_or("String").to_string();
                        data_text.clear();
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "Style" => style_id = None,
                    "Worksheet" => {
                        if let Some(sheet) = current.take() {
                            sheets.push(sheet);
                        }
                    }
                    "Data" if in_data => {
                        in_data = false;
                        let Some(sheet) = current.as_mut() else {
                            continue;
                        };
                        let text = xml_unescape_cow(&data_text).into_owned();
                        let value = match data_type.as_str() {
                            "Number" => text.trim().parse::<f64>().ok().map(num_to_cell),
                            "Boolean" => Some(SheetCell::Bool(matches!(text.trim(), "1" | "true"))),
                            "Error" => text
                                .trim()
                                .parse::<crate::types::ExcelError>()
                                .ok()
                                .map(SheetCell::Error),
                            "DateTime" => {
                                let serial = ods_date_serial(text.trim());
                                if let Some(serial) = serial {
                                    let code = if serial.fract() == 0.0 {
                                        "yyyy-mm-dd"
                                    } else if serial < 1.0 {
                                        "hh:mm:ss"
                                    } else {
                                        "yyyy-mm-dd hh:mm:ss"
                                    };
                                    sheet.cell_number_formats.insert(cell_pos, code.to_string());
                                }
                                serial.map(num_to_cell)
                            }
                            _ => (!text.is_empty()).then_some(SheetCell::Str(text.into())),
                        };
                        if let Some(value) = value {
                            if matches!(value, SheetCell::Integer(_) | SheetCell::Float(_))
                                && cell_style
                                    .as_ref()
                                    .is_some_and(|style| date_styles.contains(style))
                                && !sheet.cell_number_formats.contains_key(&cell_pos)
                            {
                                sheet
                                    .cell_number_formats
                                    .insert(cell_pos, "yyyy-mm-dd".to_string());
                            }
                            sheet.cells.insert(cell_pos, value);
                        }
                    }
                    _ => {}
                }
            }
            Ev::Text(text) if in_data => data_text.push_str(text),
            Ev::Text(_) => {}
        }
        iter.recycle_attributes(ev);
    }
    if let Some(sheet) = current.take() {
        sheets.push(sheet);
    }
    sheets
}

/// SpreadsheetML number formats: named ones (`Short Date`, `General Date`,
/// `Long Time`, ...) or a format code.
fn spreadsheetml_format_is_date(format: &str) -> bool {
    let lower = format.to_ascii_lowercase();
    lower.contains("date")
        || lower.contains("time")
        || (!lower.contains("general") && crate::formula::is_date_format(format))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn text_values_are_typed_like_excel_but_keep_codes() {
        assert_eq!(typed_text_cell("42"), Some(SheetCell::Integer(42)));
        assert_eq!(typed_text_cell("-1.5"), Some(SheetCell::Float(-1.5)));
        assert_eq!(typed_text_cell("0.5"), Some(SheetCell::Float(0.5)));
        assert_eq!(typed_text_cell("TRUE"), Some(SheetCell::Bool(true)));
        assert_eq!(
            typed_text_cell("00123"),
            Some(SheetCell::Str("00123".into()))
        );
        assert_eq!(typed_text_cell("1e5x"), Some(SheetCell::Str("1e5x".into())));
        assert_eq!(typed_text_cell("  "), None);
    }

    #[test]
    fn html_tables_become_cells_with_spans() {
        let html = r#"<html><head><style>td{}</style></head><body><table>
<tr><th>名前</th><th colspan="2">点数</th></tr>
<tr><td rowspan="2">A&amp;B</td><td>1,234</td><td x:num="0.5">50%</td></tr>
<tr><td style="mso-number-format:'\@'">007</td><td>a<br>b</td></tr>
</table></body></html>"#;
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let (cells, merges) = parse_html_tables(html, &budget).unwrap();
        assert_eq!(cells[&(1, 1)], SheetCell::Str("名前".into()));
        assert_eq!(cells[&(1, 2)], SheetCell::Str("点数".into()));
        assert_eq!(cells[&(2, 1)], SheetCell::Str("A&B".into()));
        assert_eq!(cells[&(2, 2)], SheetCell::Integer(1234));
        assert_eq!(cells[&(2, 3)], SheetCell::Float(0.5));
        assert_eq!(cells[&(3, 2)], SheetCell::Str("007".into()));
        assert_eq!(cells[&(3, 3)], SheetCell::Str("a\nb".into()));
        assert_eq!(merges, vec![((1, 2), (1, 3)), ((2, 1), (3, 1))]);
    }

    #[test]
    fn a_bare_ampersand_before_multibyte_text_is_kept() {
        for text in ["R&D部門の売上実績", "A&東京都千代田区", "&", "a&b;&é;"] {
            assert_eq!(decode_html_entities(text), text);
        }
        assert_eq!(decode_html_entities("東京&amp;大阪&#x3042;"), "東京&大阪あ");
    }

    #[test]
    fn spreadsheetml_cells_types_and_merges() {
        let xml = r#"<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Styles><Style ss:ID="d"><NumberFormat ss:Format="Short Date"/></Style></Styles>
<Worksheet ss:Name="Data"><Table>
<Row><Cell ss:MergeAcross="1"><Data ss:Type="String">Title</Data></Cell><Cell><Data ss:Type="Number">3</Data></Cell></Row>
<Row ss:Index="3"><Cell ss:Index="2" ss:StyleID="d"><Data ss:Type="Number">46327</Data></Cell><Cell><Data ss:Type="DateTime">2026-11-01T12:00:00.000</Data></Cell><Cell><Data ss:Type="Boolean">1</Data></Cell><Cell><Data ss:Type="Error">#N/A</Data></Cell></Row>
</Table></Worksheet>
<Worksheet ss:Name="Empty"/>
</Workbook>"#;
        let sheets = parse_spreadsheetml(xml);
        assert_eq!(sheets.len(), 2);
        let sheet = &sheets[0];
        assert_eq!(sheet.name, "Data");
        assert_eq!(sheet.cells[&(1, 1)], SheetCell::Str("Title".into()));
        assert_eq!(sheet.cells[&(1, 3)], SheetCell::Integer(3));
        assert_eq!(sheet.cells[&(3, 2)], SheetCell::Integer(46327));
        assert_eq!(sheet.cells[&(3, 3)], SheetCell::Float(46327.5));
        assert_eq!(sheet.cells[&(3, 4)], SheetCell::Bool(true));
        assert_eq!(
            sheet.cells[&(3, 5)],
            SheetCell::Error(crate::types::ExcelError::NA)
        );
        assert_eq!(sheet.merged_ranges, vec![((1, 1), (1, 2))]);
        assert_eq!(
            sheet.cell_number_formats.get(&(3, 2)).map(String::as_str),
            Some("yyyy-mm-dd")
        );
        assert_eq!(
            sheet.cell_number_formats.get(&(3, 3)).map(String::as_str),
            Some("yyyy-mm-dd hh:mm:ss")
        );
    }

    #[test]
    fn delimiter_and_charset_guesses() {
        assert_eq!(guess_delimiter("a\tb,c\n"), '\t');
        assert_eq!(guess_delimiter("a;b;c,d\n"), ';');
        assert_eq!(guess_delimiter("a,b\n"), ',');
        assert_eq!(
            html_charset(
                r#"<meta http-equiv="Content-Type" content="text/html; charset=Shift_JIS">"#
            )
            .as_deref(),
            Some("Shift_JIS")
        );
        assert_eq!(
            html_charset(r#"<meta charset="utf-8">"#).as_deref(),
            Some("utf-8")
        );
    }

    #[test]
    fn ole_directory_names_are_found() {
        // A minimal compound-file image: a 512-byte header, then one
        // directory sector with a root entry and an EncryptedPackage stream.
        let mut bytes = vec![0u8; 1024];
        bytes[..8].copy_from_slice(OLE_MAGIC);
        let mut entry = |offset: usize, name: &str, kind: u8| {
            let units: Vec<u16> = name.encode_utf16().collect();
            for (i, unit) in units.iter().enumerate() {
                bytes[offset + i * 2..offset + i * 2 + 2].copy_from_slice(&unit.to_le_bytes());
            }
            let len = ((units.len() + 1) * 2) as u16;
            bytes[offset + 64..offset + 66].copy_from_slice(&len.to_le_bytes());
            bytes[offset + 66] = kind;
        };
        entry(512, "Root Entry", 5);
        entry(640, "EncryptedPackage", 2);
        let path = std::env::temp_dir().join(format!("elixcee-ole-{}.xlsx", std::process::id()));
        std::fs::write(&path, &bytes).unwrap();
        let path = path.to_str().unwrap();
        assert_eq!(
            ole_stream_names(path).unwrap(),
            vec!["Root Entry".to_string(), "EncryptedPackage".to_string()]
        );
        let error = detect(path).unwrap_err();
        assert!(error.contains("password-protected"), "{error}");
        std::fs::remove_file(path).unwrap();
    }
}
