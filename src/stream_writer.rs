//! Forward-only XLSX writer: rows go straight to the worksheet XML, which
//! helper threads compress while the caller produces the next rows.
//!
//! This is the engine behind Python's `elixcee.create_stream`, and the
//! fastest way to write a large single-sheet workbook from Rust. Nothing is
//! kept per cell, so memory stays flat however many rows are written. The
//! file is written beside its destination and only renamed into place by
//! [`XlsxStreamWriter::finish`]; dropping an unfinished writer discards it.
//!
//! ```no_run
//! use elixcee::stream_writer::XlsxStreamWriter;
//! use elixcee::types::Variant;
//!
//! let mut writer = XlsxStreamWriter::create("out.xlsx").unwrap();
//! writer.append_row(&[Variant::Str("id".into()), Variant::Str("score".into())]).unwrap();
//! for i in 0..1000 {
//!     writer.append_row(&[Variant::Integer(i), Variant::Float(i as f64 / 8.0)]).unwrap();
//! }
//! writer.finish().unwrap();
//! ```
//!
//! [`XlsxStreamWriter::create_with`] takes [`StreamOptions`]: the sheet name,
//! a default font, per-column widths and number formats, and a header row
//! style (bold, frozen, autofilter). Everything is fixed before the first row,
//! so it costs nothing per cell.
//!
//! ```no_run
//! use elixcee::stream_writer::{Column, Font, HeaderStyle, StreamOptions, XlsxStreamWriter};
//! use elixcee::types::Variant;
//!
//! let options = StreamOptions {
//!     sheet_name: "売上明細".into(),
//!     font: Font::for_language("ja"),
//!     columns: vec![
//!         Column::new().width(12.0).number_format("yyyy-mm-dd"),
//!         Column::new().width(30.0),
//!         Column::new().width(14.0).number_format("#,##0.00"),
//!     ],
//!     header: HeaderStyle { bold: true, freeze: true, autofilter: true },
//! };
//! let mut writer = XlsxStreamWriter::create_with("out.xlsx", options).unwrap();
//! writer.append_row(&[Variant::Str("日付".into()), Variant::Str("品名".into()), Variant::Str("金額".into())]).unwrap();
//! writer.append_row(&[Variant::Date(46327), Variant::Str("りんご".into()), Variant::Float(1280.5)]).unwrap();
//! writer.finish().unwrap();
//! ```

use std::fmt::Write as _;
use std::fs::File;
use std::io::{BufWriter, Write};
use std::path::PathBuf;

use crate::types::Variant;
use crate::zip_out::{Method, ParallelEntry, ZipOut};

/// Uncompressed worksheet bytes compressed as one piece.
const CHUNK_BYTES: usize = crate::zip_out::SHEET_CHUNK_BYTES;
/// Deflate level of the worksheet. Compression runs beside XML generation, so
/// level 3 (about half the bytes of level 1 with zlib-rs) costs no wall time
/// on a machine with spare cores.
const SHEET_LEVEL: u32 = 3;
/// Deflate level of the small parts (the `zip` crate's default).
const PART_LEVEL: u32 = 6;

type Zip = ZipOut<BufWriter<File>>;
type Sheet = ParallelEntry<BufWriter<File>>;

/// Excel's row limit.
const MAX_ROWS: usize = 1_048_576;
/// Excel's column limit.
const MAX_COLUMNS: usize = 16_384;

const STATIC_PARTS: [(&str, &str); 3] = [
    (
        "[Content_Types].xml",
        "<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>",
    ),
    (
        "_rels/.rels",
        "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>",
    ),
    (
        "xl/_rels/workbook.xml.rels",
        "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>",
    ),
];

const SHEET_HEAD: &str = "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
const SHEET_DATA_TAIL: &[u8] = b"</sheetData>";
const SHEET_TAIL: &[u8] = b"</worksheet>";
/// Format written for [`Variant::Date`] cells in a column without its own
/// number format; matches how a `Date` displays elsewhere in elixcee.
const DATE_FORMAT: &str = "yyyy-mm-dd";

/// Settings for [`XlsxStreamWriter::create_with`]. All of them are fixed
/// before the first row. Build one with struct-update syntax:
/// `StreamOptions { sheet_name: "売上".into(), ..Default::default() }`.
#[derive(Debug, Clone, PartialEq)]
pub struct StreamOptions {
    /// Worksheet name (default `Sheet1`): 1 to 31 characters, none of
    /// `[ ] : * ? / \`, not starting or ending with `'`. CJK names are fine.
    pub sheet_name: String,
    /// Workbook default font. `None` leaves it to the opening application.
    pub font: Option<Font>,
    /// Width and number format of columns A, B, C, ... in order. Columns past
    /// the end of the list use the defaults.
    pub columns: Vec<Column>,
    /// How the first appended row is styled.
    pub header: HeaderStyle,
}

impl StreamOptions {
    /// Check the options without writing anything: the errors
    /// [`XlsxStreamWriter::create_with`] would return for them.
    pub fn validate(&self) -> Result<(), String> {
        validate_sheet_name(&self.sheet_name)?;
        if self.columns.len() > MAX_COLUMNS {
            return Err(format!("a worksheet holds at most {MAX_COLUMNS} columns"));
        }
        for column in &self.columns {
            if let Some(width) = column.width
                && !(0.0..=255.0).contains(&width)
            {
                return Err(format!("column width must be 0 to 255, got {width}"));
            }
            if column.number_format.as_deref() == Some("") {
                return Err("column number format must not be empty".to_string());
            }
        }
        if let Some(font) = &self.font {
            if font.name.is_empty() {
                return Err("font name must not be empty".to_string());
            }
            if !(1.0..=409.0).contains(&font.size) {
                return Err(format!(
                    "font size must be 1 to 409 points, got {}",
                    font.size
                ));
            }
        }
        Ok(())
    }
}

impl Default for StreamOptions {
    fn default() -> Self {
        Self {
            sheet_name: "Sheet1".to_string(),
            font: None,
            columns: Vec::new(),
            header: HeaderStyle::default(),
        }
    }
}

/// A workbook default font.
#[derive(Debug, Clone, PartialEq)]
pub struct Font {
    /// Face name, e.g. `Yu Gothic`, `Meiryo`, `Microsoft YaHei`, `Malgun Gothic`.
    pub name: String,
    /// Size in points.
    pub size: f64,
    /// Font charset (`128` Japanese, `134` Simplified Chinese, `136`
    /// Traditional Chinese, `129` Korean). [`Font::new`] fills it in for
    /// common CJK faces.
    pub charset: Option<u8>,
}

impl Font {
    /// A font of `name` at `size` points, with the charset of well-known
    /// Japanese, Chinese and Korean faces filled in.
    pub fn new(name: impl Into<String>, size: f64) -> Self {
        let name = name.into();
        let charset = cjk_charset(&name);
        Self {
            name,
            size,
            charset,
        }
    }

    /// The usual Office default font for a language tag: `ja` → Yu Gothic,
    /// `zh-Hans`/`zh-CN`/`zh-SG`/`zh` → DengXian, `zh-Hant`/`zh-TW`/`zh-HK`/`zh-MO`
    /// → Microsoft JhengHei, `ko` → Malgun Gothic, all at 11 pt. `None` for
    /// other languages.
    pub fn for_language(tag: &str) -> Option<Self> {
        let tag = tag.to_ascii_lowercase().replace('_', "-");
        let name = match tag.as_str() {
            t if t == "ja" || t.starts_with("ja-") => "Yu Gothic",
            t if t == "ko" || t.starts_with("ko-") => "Malgun Gothic",
            t if t.starts_with("zh-hant") || ["zh-tw", "zh-hk", "zh-mo"].contains(&t) => {
                "Microsoft JhengHei"
            }
            t if t == "zh" || t.starts_with("zh-") => "DengXian",
            _ => return None,
        };
        Some(Self::new(name, 11.0))
    }
}

fn cjk_charset(name: &str) -> Option<u8> {
    let lower = name.to_ascii_lowercase();
    let has = |needles: &[&str]| needles.iter().any(|n| lower.contains(n));
    if has(&[
        "yu gothic",
        "yu mincho",
        "meiryo",
        "ms gothic",
        "ms pgothic",
        "ms mincho",
        "ms pmincho",
        "ms ui gothic",
        "hiragino",
        "biz ud",
        "游",
        "メイリオ",
        "ｍｓ",
    ]) {
        Some(128)
    } else if has(&[
        "jhenghei",
        "pmingliu",
        "mingliu",
        "dfkai",
        "微軟正黑",
        "新細明體",
    ]) {
        Some(136)
    } else if has(&[
        "yahei",
        "dengxian",
        "simsun",
        "simhei",
        "kaiti",
        "fangsong",
        "等线",
        "微软雅黑",
        "宋体",
        "黑体",
    ]) {
        Some(134)
    } else if has(&[
        "malgun", "gulim", "dotum", "batang", "gungsuh", "맑은", "굴림", "돋움",
    ]) {
        Some(129)
    } else {
        None
    }
}

/// Width and number format of one column.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Column {
    /// Width in characters of the default font (Excel's column width unit).
    /// See [`display_width`] to size a column from its text.
    pub width: Option<f64>,
    /// Number format code for the column's cells, e.g. `yyyy-mm-dd`,
    /// `yyyy-mm-dd hh:mm:ss` or `#,##0.00`.
    pub number_format: Option<String>,
}

impl Column {
    /// A column with default width and format.
    pub fn new() -> Self {
        Self::default()
    }

    /// Set the width, in characters.
    pub fn width(mut self, width: f64) -> Self {
        self.width = Some(width);
        self
    }

    /// Set the number format code.
    pub fn number_format(mut self, code: impl Into<String>) -> Self {
        self.number_format = Some(code.into());
        self
    }
}

/// Style of the first appended row.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct HeaderStyle {
    /// Bold font on row 1.
    pub bold: bool,
    /// Freeze the pane below row 1, so it stays visible while scrolling.
    pub freeze: bool,
    /// An autofilter over row 1 and the rows written under it.
    pub autofilter: bool,
}

/// Display width of `text` in columns, counting East Asian wide and
/// fullwidth characters (CJK ideographs, kana, Hangul, fullwidth forms,
/// most emoji) as 2 and the rest as 1. Use the widest value of a column (plus
/// a little padding) as [`Column::width`].
pub fn display_width(text: &str) -> usize {
    text.chars().map(char_width).sum()
}

fn char_width(c: char) -> usize {
    let c = c as u32;
    let wide = matches!(c,
        0x1100..=0x115F
        | 0x2E80..=0x303E
        | 0x3041..=0x33FF
        | 0x3400..=0x4DBF
        | 0x4E00..=0x9FFF
        | 0xA000..=0xA4CF
        | 0xA960..=0xA97F
        | 0xAC00..=0xD7A3
        | 0xF900..=0xFAFF
        | 0xFE10..=0xFE19
        | 0xFE30..=0xFE6F
        | 0xFF00..=0xFF60
        | 0xFFE0..=0xFFE6
        | 0x1F300..=0x1F64F
        | 0x1F900..=0x1F9FF
        | 0x20000..=0x3FFFD);
    if wide { 2 } else { 1 }
}

fn validate_sheet_name(name: &str) -> Result<(), String> {
    let len = name.chars().count();
    if len == 0 || len > 31 {
        return Err(format!(
            "sheet name must be 1 to 31 characters, got {len}: {name:?}"
        ));
    }
    if let Some(bad) = name.chars().find(|c| "[]:*?/\\".contains(*c)) {
        return Err(format!("sheet name {name:?} contains {bad:?}"));
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Err(format!(
            "sheet name {name:?} must not start or end with an apostrophe"
        ));
    }
    if name.chars().any(|c| c.is_control()) {
        return Err(format!("sheet name {name:?} contains a control character"));
    }
    Ok(())
}

/// Built-in number formats that need no `<numFmt>` entry.
fn builtin_format_id(code: &str) -> Option<u32> {
    Some(match code {
        "General" => 0,
        "0" => 1,
        "0.00" => 2,
        "#,##0" => 3,
        "#,##0.00" => 4,
        "0%" => 9,
        "0.00%" => 10,
        "0.00E+00" => 11,
        "@" => 49,
        _ => return None,
    })
}

/// Fonts, number formats and cell formats used by the writer, interned
/// before the first row.
struct Styles {
    /// `(numFmtId, code)` of custom formats.
    formats: Vec<(u32, String)>,
    /// `(numFmtId, bold)` per `cellXfs` entry; entry 0 is the default.
    xfs: Vec<(u32, bool)>,
}

impl Styles {
    fn new() -> Self {
        Self {
            formats: Vec::new(),
            xfs: vec![(0, false)],
        }
    }

    fn format_id(&mut self, code: &str) -> u32 {
        if let Some(id) = builtin_format_id(code) {
            return id;
        }
        if let Some((id, _)) = self.formats.iter().find(|(_, c)| c == code) {
            return *id;
        }
        let id = 164 + self.formats.len() as u32;
        self.formats.push((id, code.to_string()));
        id
    }

    fn xf(&mut self, code: Option<&str>, bold: bool) -> u32 {
        let format = code.map_or(0, |code| self.format_id(code));
        let key = (format, bold);
        if let Some(index) = self.xfs.iter().position(|xf| *xf == key) {
            return index as u32;
        }
        self.xfs.push(key);
        (self.xfs.len() - 1) as u32
    }

    fn xml(&self, font: Option<&Font>) -> String {
        let mut out = String::from(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n",
        );
        if !self.formats.is_empty() {
            let _ = write!(out, "<numFmts count=\"{}\">", self.formats.len());
            for (id, code) in &self.formats {
                let _ = write!(
                    out,
                    "<numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
                    crate::xml_escape(code)
                );
            }
            out.push_str("</numFmts>\n");
        }
        let font_xml = |bold: bool| {
            let mut xml = String::from("<font>");
            if bold {
                xml.push_str("<b/>");
            }
            if let Some(font) = font {
                let _ = write!(
                    xml,
                    "<sz val=\"{}\"/><name val=\"{}\"/>",
                    font.size,
                    crate::xml_escape(&font.name)
                );
                if let Some(charset) = font.charset {
                    let _ = write!(xml, "<charset val=\"{charset}\"/>");
                }
            }
            xml.push_str("</font>");
            xml
        };
        let bold_used = self.xfs.iter().any(|(_, bold)| *bold);
        let _ = write!(
            out,
            "<fonts count=\"{}\">{}{}</fonts>",
            1 + bold_used as usize,
            font_xml(false),
            if bold_used {
                font_xml(true)
            } else {
                String::new()
            }
        );
        out.push_str("\n<fills><fill><patternFill/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>\n<borders><border/></borders>\n<cellStyleXfs><xf/></cellStyleXfs>\n");
        let _ = write!(out, "<cellXfs count=\"{}\">", self.xfs.len());
        for (index, (format, bold)) in self.xfs.iter().enumerate() {
            if index == 0 {
                out.push_str("<xf/>");
                continue;
            }
            let font_id = *bold as u8;
            let _ = write!(
                out,
                "<xf numFmtId=\"{format}\" fontId=\"{font_id}\" fillId=\"0\" borderId=\"0\" xfId=\"0\""
            );
            if *format != 0 {
                out.push_str(" applyNumberFormat=\"1\"");
            }
            if *bold {
                out.push_str(" applyFont=\"1\"");
            }
            out.push_str("/>");
        }
        out.push_str("</cellXfs>\n<cellStyles><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>\n</styleSheet>\n");
        out
    }
}

/// `cellXfs` indexes for one column: one for dates, one for everything else.
#[derive(Clone, Copy, Default)]
struct ColumnStyle {
    value: u32,
    date: u32,
}

/// Per-column cell styles for body rows and the header row.
struct Layout {
    body: Vec<ColumnStyle>,
    body_default: ColumnStyle,
    header: Vec<ColumnStyle>,
    header_default: ColumnStyle,
}

impl Layout {
    fn new(options: &StreamOptions, styles: &mut Styles) -> Self {
        let bold = options.header.bold;
        let mut column = |format: Option<&str>, bold: bool| ColumnStyle {
            value: styles.xf(format, bold),
            date: styles.xf(Some(format.unwrap_or(DATE_FORMAT)), bold),
        };
        let body_default = column(None, false);
        let header_default = column(None, bold);
        let body = options
            .columns
            .iter()
            .map(|c| column(c.number_format.as_deref(), false))
            .collect();
        let header = options
            .columns
            .iter()
            .map(|c| column(c.number_format.as_deref(), bold))
            .collect();
        Self {
            body,
            body_default,
            header,
            header_default,
        }
    }

    fn style(&self, header: bool, column: usize, value: &Variant) -> u32 {
        let style = if header {
            self.header.get(column).unwrap_or(&self.header_default)
        } else {
            self.body.get(column).unwrap_or(&self.body_default)
        };
        if matches!(value, Variant::Date(_)) {
            style.date
        } else {
            style.value
        }
    }
}

/// `<sheetViews>` and `<cols>`: everything that goes before `<sheetData>`.
fn sheet_head(options: &StreamOptions, layout: &Layout) -> Vec<u8> {
    let mut out = String::from(SHEET_HEAD);
    if options.header.freeze {
        out.push_str("<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>");
    }
    let cols: Vec<(usize, &Column)> = options
        .columns
        .iter()
        .enumerate()
        .filter(|(_, c)| c.width.is_some() || c.number_format.is_some())
        .collect();
    if !cols.is_empty() {
        out.push_str("<cols>");
        for (index, column) in cols {
            let n = index + 1;
            let _ = write!(out, "<col min=\"{n}\" max=\"{n}\"");
            if let Some(width) = column.width {
                let _ = write!(out, " width=\"{width}\" customWidth=\"1\"");
            }
            let style = layout.body[index].value;
            if style != 0 {
                let _ = write!(out, " style=\"{style}\"");
            }
            out.push_str("/>");
        }
        out.push_str("</cols>");
    }
    out.push_str("<sheetData>");
    out.into_bytes()
}

fn column_name(mut col: usize) -> String {
    let mut name = Vec::new();
    while col > 0 {
        col -= 1;
        name.push(b'A' + (col % 26) as u8);
        col /= 26;
    }
    name.reverse();
    String::from_utf8(name).unwrap_or_default()
}

fn workbook_xml(sheet_name: &str, filter: Option<&str>) -> String {
    let mut out = String::from(
        "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>",
    );
    let _ = write!(
        out,
        "<sheet name=\"{}\" sheetId=\"1\" r:id=\"rId1\"/></sheets>",
        crate::xml_escape(sheet_name)
    );
    if let Some(range) = filter {
        let quoted = format!("'{}'", sheet_name.replace('\'', "''"));
        let _ = write!(
            out,
            "<definedNames><definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">{}!{}</definedName></definedNames>",
            crate::xml_escape(&quoted),
            absolute_range(range)
        );
    }
    out.push_str("</workbook>");
    out
}

/// `A1:C10` → `$A$1:$C$10`.
fn absolute_range(range: &str) -> String {
    range
        .split(':')
        .map(|cell| {
            let split = cell
                .find(|c: char| c.is_ascii_digit())
                .unwrap_or(cell.len());
            format!("${}${}", &cell[..split], &cell[split..])
        })
        .collect::<Vec<_>>()
        .join(":")
}

/// A single-sheet XLSX writer that appends whole rows. See the module docs.
pub struct XlsxStreamWriter {
    path: String,
    temporary: PathBuf,
    /// The worksheet entry, compressed by helper threads that hold the ZIP.
    sink: Option<Sheet>,
    buf: Vec<u8>,
    rows: usize,
    sheet_name: String,
    autofilter: bool,
    /// Widest row so far, for the autofilter range.
    columns: usize,
    layout: Layout,
    /// Kept until `finish`: [`append_row_with_formats`](Self::append_row_with_formats)
    /// can add cell styles after the first row.
    styles: Styles,
    font: Option<Font>,
    /// Each column's own number format, which wins over a cell's default.
    column_formats: Vec<Option<String>>,
    header_bold: bool,
}

impl XlsxStreamWriter {
    /// Start writing `path` (an XLSX package). The destination is only replaced by
    /// [`finish`](Self::finish).
    pub fn create(path: &str) -> Result<Self, String> {
        Self::create_with(path, StreamOptions::default())
    }

    /// [`create`](Self::create) with a sheet name, default font, column
    /// widths and number formats, and a header row style.
    pub fn create_with(path: &str, options: StreamOptions) -> Result<Self, String> {
        options.validate()?;
        let mut styles = Styles::new();
        let layout = Layout::new(&options, &mut styles);
        let head = sheet_head(&options, &layout);
        let (temporary, file) = crate::create_atomic_output_temp(path)?;
        let sheet = match open_zip(file) {
            Ok(sheet) => sheet,
            Err(error) => {
                let _ = std::fs::remove_file(&temporary);
                return Err(error);
            }
        };
        let mut writer = Self {
            path: path.to_string(),
            temporary,
            sink: Some(sheet),
            buf: Vec::with_capacity(CHUNK_BYTES + 4096),
            rows: 0,
            sheet_name: options.sheet_name,
            autofilter: options.header.autofilter,
            columns: 0,
            layout,
            styles,
            font: options.font,
            column_formats: options
                .columns
                .iter()
                .map(|column| column.number_format.clone())
                .collect(),
            header_bold: options.header.bold,
        };
        writer.buf.extend_from_slice(&head);
        Ok(writer)
    }

    /// Number of rows appended so far.
    pub fn row_count(&self) -> usize {
        self.rows
    }

    /// Append the next row, starting at column A. `Empty` and `Null` cells are
    /// skipped; strings are written inline (no shared-string table); `Date`
    /// cells are serial numbers formatted as `yyyy-mm-dd`, or with the
    /// column's number format. Errors leave the
    /// writer unusable; drop it to discard the temporary file.
    pub fn append_row(&mut self, values: &[Variant]) -> Result<(), String> {
        self.append_row_with_formats(values, &[])
    }

    /// [`append_row`](Self::append_row) where `formats[i]`, when set, is the
    /// number format cell `i` gets unless its column has its own: how a
    /// date-time or time of day (a `Float` serial) is shown as one. Missing
    /// entries mean no format, as in `append_row`.
    pub fn append_row_with_formats(
        &mut self,
        values: &[Variant],
        formats: &[Option<&str>],
    ) -> Result<(), String> {
        if self.sink.is_none() {
            return Err("stream writer is closed".to_string());
        }
        if self.rows >= MAX_ROWS {
            return Err(format!("a worksheet holds at most {MAX_ROWS} rows"));
        }
        if values.len() > MAX_COLUMNS {
            return Err(format!(
                "a worksheet row holds at most {MAX_COLUMNS} columns"
            ));
        }
        self.rows += 1;
        let row = self.rows;
        let header = row == 1;
        self.columns = self.columns.max(values.len());
        let layout = &self.layout;
        let styles = &mut self.styles;
        let column_formats = &self.column_formats;
        let bold = header && self.header_bold;
        let buf = &mut self.buf;
        buf.extend_from_slice(b"<row r=\"");
        push_u64(buf, row as u64);
        buf.extend_from_slice(b"\">");
        let mut cell_ref = [0u8; 20];
        for (index, value) in values.iter().enumerate() {
            if matches!(value, Variant::Empty | Variant::Null) {
                continue;
            }
            let reference = cell_reference(row as u32, index as u32 + 1, &mut cell_ref);
            let style = match formats.get(index).copied().flatten() {
                Some(code) => {
                    let own = column_formats.get(index).and_then(|f| f.as_deref());
                    styles.xf(Some(own.unwrap_or(code)), bold)
                }
                None => layout.style(header, index, value),
            };
            push_cell(buf, reference, style, value);
        }
        buf.extend_from_slice(b"</row>");
        if self.buf.len() >= CHUNK_BYTES {
            self.send()?;
        }
        Ok(())
    }

    /// Finish the workbook, sync it to disk and move it into place.
    pub fn finish(self) -> Result<(), String> {
        self.finish_with(true)
    }

    /// [`finish`](Self::finish) without the final `fsync`, for disposable or
    /// cache output.
    pub fn finish_fast(self) -> Result<(), String> {
        self.finish_with(false)
    }

    fn finish_with(mut self, durable: bool) -> Result<(), String> {
        let result = self.close_zip(durable);
        let result =
            result.and_then(|()| crate::publish_atomic_output(&self.path, &self.temporary));
        if result.is_err() {
            let _ = std::fs::remove_file(&self.temporary);
        }
        // Published or removed: nothing for Drop to clean up.
        self.temporary = PathBuf::new();
        result
    }

    fn close_zip(&mut self, durable: bool) -> Result<(), String> {
        self.buf.extend_from_slice(SHEET_DATA_TAIL);
        let filter = (self.autofilter && self.rows > 0 && self.columns > 0)
            .then(|| format!("A1:{}{}", column_name(self.columns), self.rows));
        if let Some(range) = &filter {
            let _ = write!(FmtBytes(&mut self.buf), "<autoFilter ref=\"{range}\"/>");
        }
        self.buf.extend_from_slice(SHEET_TAIL);
        self.send()?;
        let sheet = self
            .sink
            .take()
            .ok_or_else(|| "stream writer is closed".to_string())?;
        (|| -> std::io::Result<()> {
            let mut zip = sheet.finish()?;
            zip.start_file("xl/workbook.xml", Method::Deflated(PART_LEVEL))?;
            zip.write_all(workbook_xml(&self.sheet_name, filter.as_deref()).as_bytes())?;
            zip.start_file("xl/styles.xml", Method::Deflated(PART_LEVEL))?;
            zip.write_all(self.styles.xml(self.font.as_ref()).as_bytes())?;
            let mut file = zip.finish()?;
            file.flush()?;
            if durable {
                file.get_ref().sync_all()?;
            }
            Ok(())
        })()
        .map_err(|error| error.to_string())
    }

    fn send(&mut self) -> Result<(), String> {
        if self.buf.is_empty() {
            return Ok(());
        }
        let sheet = self
            .sink
            .as_mut()
            .ok_or_else(|| "stream writer is closed".to_string())?;
        if let Err(error) = sheet.submit(&mut self.buf) {
            // The threads' own error explains a stopped pipeline.
            let sheet = self.sink.take().expect("checked above");
            return Err(match sheet.finish() {
                Err(cause) => cause.to_string(),
                Ok(_) => error.to_string(),
            });
        }
        Ok(())
    }
}

impl Drop for XlsxStreamWriter {
    fn drop(&mut self) {
        // Stops the compression threads.
        drop(self.sink.take());
        if !self.temporary.as_os_str().is_empty() {
            let _ = std::fs::remove_file(&self.temporary);
        }
    }
}

/// `fmt::Write` over a byte buffer, for `write!` into the worksheet XML.
struct FmtBytes<'a>(&'a mut Vec<u8>);

impl std::fmt::Write for FmtBytes<'_> {
    fn write_str(&mut self, s: &str) -> std::fmt::Result {
        self.0.extend_from_slice(s.as_bytes());
        Ok(())
    }
}

/// Write the fixed parts and start the worksheet entry.
fn open_zip(file: File) -> Result<Sheet, String> {
    let mut zip = Zip::new(BufWriter::with_capacity(64 * 1024, file));
    (|| -> std::io::Result<Sheet> {
        for (part, content) in STATIC_PARTS {
            zip.start_file(part, Method::Deflated(PART_LEVEL))?;
            zip.write_all(content.as_bytes())?;
        }
        zip.start_parallel(
            "xl/worksheets/sheet1.xml",
            SHEET_LEVEL,
            crate::zip_out::deflate_threads(),
            CHUNK_BYTES,
        )
    })()
    .map_err(|error| error.to_string())
}

fn push_u64(out: &mut Vec<u8>, mut n: u64) {
    let mut digits = [0u8; 20];
    let mut start = digits.len();
    loop {
        start -= 1;
        digits[start] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    out.extend_from_slice(&digits[start..]);
}

/// `A1`-style reference into `buffer`.
fn cell_reference(row: u32, mut col: u32, buffer: &mut [u8; 20]) -> &[u8] {
    let mut start = buffer.len();
    let mut n = row;
    loop {
        start -= 1;
        buffer[start] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    while col > 0 {
        col -= 1;
        start -= 1;
        buffer[start] = b'A' + (col % 26) as u8;
        col /= 26;
    }
    &buffer[start..]
}

/// Append `text` with the five XML entities escaped (same output as
/// `crate::xml_escape`), copying unescaped runs in one go.
fn push_escaped(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    // Control characters, a carriage return, U+FFFE/U+FFFF (UTF-8 EF BF BE/BF)
    // and a literal `_xHHHH_` need `crate::xml_escape`'s full treatment.
    if bytes
        .iter()
        .any(|&b| (b < 0x20 && b != b'\t' && b != b'\n') || b == b'_' || b == 0xEF)
    {
        out.extend_from_slice(crate::xml_escape(text).as_bytes());
        return;
    }
    let mut run = 0;
    for (index, &byte) in bytes.iter().enumerate() {
        let entity: &[u8] = match byte {
            b'&' => b"&amp;",
            b'<' => b"&lt;",
            b'>' => b"&gt;",
            b'"' => b"&quot;",
            b'\'' => b"&apos;",
            _ => continue,
        };
        out.extend_from_slice(&bytes[run..index]);
        out.extend_from_slice(entity);
        run = index + 1;
    }
    out.extend_from_slice(&bytes[run..]);
}

fn push_style(out: &mut Vec<u8>, style: u32) {
    if style != 0 {
        out.extend_from_slice(b" s=\"");
        push_u64(out, style as u64);
        out.push(b'"');
    }
}

fn push_inline_string(out: &mut Vec<u8>, reference: &[u8], style: u32, text: &str) {
    out.extend_from_slice(b"<c r=\"");
    out.extend_from_slice(reference);
    out.push(b'"');
    push_style(out, style);
    out.extend_from_slice(b" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
    push_escaped(out, text);
    out.extend_from_slice(b"</t></is></c>");
}

/// One cell, the same XML the Python stream writer has always produced, plus
/// an `s` attribute when `style` is not the default.
fn push_cell(out: &mut Vec<u8>, reference: &[u8], style: u32, value: &Variant) {
    let open = |out: &mut Vec<u8>, type_attr: &[u8]| {
        out.extend_from_slice(b"<c r=\"");
        out.extend_from_slice(reference);
        out.push(b'"');
        push_style(out, style);
        out.extend_from_slice(type_attr);
        out.extend_from_slice(b"><v>");
    };
    match value {
        Variant::Empty | Variant::Null => {}
        Variant::Integer(n) | Variant::Date(n) => {
            open(out, b"");
            if *n < 0 {
                out.push(b'-');
            }
            push_u64(out, n.unsigned_abs());
            out.extend_from_slice(b"</v></c>");
        }
        Variant::Float(f) if !f.is_finite() => {
            // XLSX has no NaN/infinity number; see `nonfinite_cell_error`.
            let error = crate::float_text::nonfinite_cell_error(*f)
                .expect("a non-finite value maps to an error");
            push_cell(out, reference, style, &Variant::Error(error));
        }
        Variant::Float(f) => {
            open(out, b"");
            match crate::float_text::FloatText::default().display(*f) {
                Some(text) => out.extend_from_slice(text.as_bytes()),
                None => {
                    let _ = write!(out, "{f}");
                }
            }
            out.extend_from_slice(b"</v></c>");
        }
        Variant::Boolean(b) => {
            open(out, b" t=\"b\"");
            out.push(if *b { b'1' } else { b'0' });
            out.extend_from_slice(b"</v></c>");
        }
        Variant::Str(text) => push_inline_string(out, reference, style, text),
        Variant::Error(error) => {
            open(out, b" t=\"e\"");
            push_escaped(out, error.as_str());
            out.extend_from_slice(b"</v></c>");
        }
        other => {
            out.extend_from_slice(b"<c r=\"");
            out.extend_from_slice(reference);
            out.push(b'"');
            push_style(out, style);
            out.extend_from_slice(b" t=\"inlineStr\"><is><t>");
            push_escaped(out, &format!("{other:?}"));
            out.extend_from_slice(b"</t></is></c>");
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cell_xml(value: &Variant) -> String {
        let mut out = Vec::new();
        push_cell(&mut out, b"B7", 0, value);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn nan_and_infinity_are_written_as_error_cells() {
        assert_eq!(
            cell_xml(&Variant::Float(f64::NAN)),
            "<c r=\"B7\" t=\"e\"><v>#NUM!</v></c>"
        );
        for value in [f64::INFINITY, f64::NEG_INFINITY] {
            assert_eq!(
                cell_xml(&Variant::Float(value)),
                "<c r=\"B7\" t=\"e\"><v>#DIV/0!</v></c>"
            );
        }
    }

    #[test]
    fn strings_escape_what_xml_cannot_carry_like_the_workbook_writer() {
        assert_eq!(
            cell_xml(&Variant::Str("x\ry\u{1}\u{FFFF}_x0041_".into())),
            "<c r=\"B7\" t=\"inlineStr\"><is><t xml:space=\"preserve\">x&#13;y_x0001__xFFFF__x005F_x0041_</t></is></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Str("tab\tline\n_plain_".into())),
            "<c r=\"B7\" t=\"inlineStr\"><is><t xml:space=\"preserve\">tab\tline\n_plain_</t></is></c>"
        );
    }

    #[test]
    fn cells_match_the_original_stream_writer_xml() {
        assert_eq!(
            cell_xml(&Variant::Integer(-42)),
            "<c r=\"B7\"><v>-42</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Float(0.125)),
            "<c r=\"B7\"><v>0.125</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Boolean(true)),
            "<c r=\"B7\" t=\"b\"><v>1</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Str("a<b & 'c'".into())),
            "<c r=\"B7\" t=\"inlineStr\"><is><t xml:space=\"preserve\">a&lt;b &amp; &apos;c&apos;</t></is></c>"
        );
        assert_eq!(cell_xml(&Variant::Empty), "");
    }

    #[test]
    fn references_cover_multi_letter_columns() {
        let mut buffer = [0u8; 20];
        assert_eq!(cell_reference(1, 1, &mut buffer), b"A1");
        assert_eq!(cell_reference(10, 27, &mut buffer), b"AA10");
        assert_eq!(
            cell_reference(1_048_576, 16_384, &mut buffer),
            b"XFD1048576"
        );
    }

    #[test]
    fn writes_a_workbook_the_reader_reads_back() {
        let dir =
            std::env::temp_dir().join(format!("elixcee-stream-writer-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.xlsx");
        let path = path.to_str().unwrap();
        let mut writer = XlsxStreamWriter::create(path).unwrap();
        writer
            .append_row(&[Variant::Str("n".into()), Variant::Str("half".into())])
            .unwrap();
        // Enough rows to cross several chunks.
        for i in 0..50_000i64 {
            writer
                .append_row(&[Variant::Integer(i), Variant::Float(i as f64 / 2.0)])
                .unwrap();
        }
        assert_eq!(writer.row_count(), 50_001);
        writer.finish().unwrap();
        let values = crate::reader::read_values(path, None).unwrap();
        assert_eq!((values.rows(), values.cols()), (50_001, 2));
        let last: Vec<_> = values.iter().skip(values.len() - 2).collect();
        assert_eq!(last[0].2, crate::reader::CellValueRef::Int(49_999));
        assert_eq!(last[1].2, crate::reader::CellValueRef::Float(24_999.5));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    fn read_part(path: &str, part: &str) -> String {
        let file = std::fs::File::open(path).unwrap();
        let mut zip = zip::ZipArchive::new(file).unwrap();
        let mut text = String::new();
        std::io::Read::read_to_string(&mut zip.by_name(part).unwrap(), &mut text).unwrap();
        text
    }

    fn temp_path(name: &str) -> (std::path::PathBuf, String) {
        let dir =
            std::env::temp_dir().join(format!("elixcee-stream-{name}-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.xlsx").to_str().unwrap().to_string();
        (dir, path)
    }

    #[test]
    fn dates_are_numeric_with_a_date_style_and_null_is_skipped() {
        let (dir, path) = temp_path("dates");
        let mut writer = XlsxStreamWriter::create(&path).unwrap();
        writer
            .append_row(&[Variant::Str("日付".into()), Variant::Str("金額".into())])
            .unwrap();
        writer
            .append_row(&[Variant::Date(46327), Variant::Null, Variant::Integer(5)])
            .unwrap();
        writer.finish().unwrap();
        let sheet = read_part(&path, "xl/worksheets/sheet1.xml");
        assert!(
            sheet.contains(
                "<row r=\"2\"><c r=\"A2\" s=\"1\"><v>46327</v></c><c r=\"C2\"><v>5</v></c></row>"
            ),
            "{sheet}"
        );
        let styles = read_part(&path, "xl/styles.xml");
        assert!(
            styles.contains("<numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/>"),
            "{styles}"
        );
        assert!(
            styles.contains("<xf numFmtId=\"164\" fontId=\"0\""),
            "{styles}"
        );
        let typed = crate::reader::read_typed_values(&path, None).unwrap();
        let date = typed
            .iter_typed()
            .find(|cell| (cell.0, cell.1) == (2, 1))
            .unwrap();
        match date.2 {
            crate::reader::TypedValueRef::DateTime(d) => assert_eq!(d.serial(), 46327.0),
            other => panic!("expected a date, got {other:?}"),
        }
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn options_set_sheet_name_font_columns_and_header() {
        let (dir, path) = temp_path("options");
        let options = StreamOptions {
            sheet_name: "売上'明細".into(),
            font: Font::for_language("ja"),
            columns: vec![
                Column::new()
                    .width(12.0)
                    .number_format("yyyy-mm-dd hh:mm:ss"),
                Column::new().width(30.0),
                Column::new().number_format("#,##0.00"),
            ],
            header: HeaderStyle {
                bold: true,
                freeze: true,
                autofilter: true,
            },
        };
        let mut writer = XlsxStreamWriter::create_with(&path, options).unwrap();
        writer
            .append_row(&[
                Variant::Str("日時".into()),
                Variant::Str("品名".into()),
                Variant::Str("金額".into()),
            ])
            .unwrap();
        writer
            .append_row(&[
                Variant::Float(46327.5),
                Variant::Str("りんご".into()),
                Variant::Float(1280.5),
            ])
            .unwrap();
        writer
            .append_row(&[Variant::Date(46328), Variant::Empty, Variant::Integer(3)])
            .unwrap();
        writer.finish().unwrap();

        let workbook = read_part(&path, "xl/workbook.xml");
        assert!(
            workbook.contains("<sheet name=\"売上&apos;明細\""),
            "{workbook}"
        );
        assert!(
            workbook
                .contains("hidden=\"1\">&apos;売上&apos;&apos;明細&apos;!$A$1:$C$3</definedName>"),
            "{workbook}"
        );
        let styles = read_part(&path, "xl/styles.xml");
        assert!(
            styles.contains("<sz val=\"11\"/><name val=\"Yu Gothic\"/><charset val=\"128\"/>"),
            "{styles}"
        );
        assert!(styles.contains("<font><b/><sz val=\"11\"/>"), "{styles}");
        assert!(
            styles.contains("formatCode=\"yyyy-mm-dd hh:mm:ss\""),
            "{styles}"
        );
        let sheet = read_part(&path, "xl/worksheets/sheet1.xml");
        assert!(
            sheet.contains(
                "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>"
            ),
            "{sheet}"
        );
        assert!(
            sheet.contains("<col min=\"1\" max=\"1\" width=\"12\" customWidth=\"1\" style=\""),
            "{sheet}"
        );
        assert!(
            sheet.contains("<col min=\"2\" max=\"2\" width=\"30\" customWidth=\"1\"/>"),
            "{sheet}"
        );
        assert!(
            sheet.ends_with("</sheetData><autoFilter ref=\"A1:C3\"/></worksheet>"),
            "{sheet}"
        );
        // Order inside <worksheet>: sheetViews, cols, sheetData.
        let views = sheet.find("<sheetViews>").unwrap();
        let cols = sheet.find("<cols>").unwrap();
        assert!(views < cols && cols < sheet.find("<sheetData>").unwrap());

        // The reader finds the sheet by name and sees the dates.
        let typed = crate::reader::read_typed_values(&path, Some("売上'明細")).unwrap();
        let cells: Vec<_> = typed.iter_typed().collect();
        let cell = |r, c| {
            cells
                .iter()
                .find(|cell| (cell.0, cell.1) == (r, c))
                .unwrap()
                .2
        };
        assert!(matches!(
            cell(2, 1),
            crate::reader::TypedValueRef::DateTime(_)
        ));
        assert!(matches!(
            cell(3, 1),
            crate::reader::TypedValueRef::DateTime(_)
        ));
        assert!(matches!(cell(2, 3), crate::reader::TypedValueRef::Float(_)));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn invalid_options_are_rejected_before_any_file_is_made() {
        let (dir, path) = temp_path("invalid");
        for name in ["", "a/b", "'quoted'", "1234567890123456789012345678901x"] {
            let options = StreamOptions {
                sheet_name: name.into(),
                ..Default::default()
            };
            assert!(
                XlsxStreamWriter::create_with(&path, options).is_err(),
                "{name}"
            );
        }
        let options = StreamOptions {
            columns: vec![Column::new().width(300.0)],
            ..Default::default()
        };
        assert!(XlsxStreamWriter::create_with(&path, options).is_err());
        assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 0);
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn fonts_and_widths_know_cjk() {
        assert_eq!(Font::new("Meiryo", 10.0).charset, Some(128));
        assert_eq!(Font::new("游ゴシック", 11.0).charset, Some(128));
        assert_eq!(Font::new("Microsoft YaHei", 11.0).charset, Some(134));
        assert_eq!(Font::new("Microsoft JhengHei", 11.0).charset, Some(136));
        assert_eq!(Font::new("Malgun Gothic", 11.0).charset, Some(129));
        assert_eq!(Font::new("Calibri", 11.0).charset, None);
        assert_eq!(Font::for_language("zh-CN").unwrap().name, "DengXian");
        assert_eq!(
            Font::for_language("zh_TW").unwrap().name,
            "Microsoft JhengHei"
        );
        assert_eq!(Font::for_language("ko-KR").unwrap().name, "Malgun Gothic");
        assert_eq!(Font::for_language("en"), None);
        assert_eq!(display_width("abc"), 3);
        assert_eq!(display_width("売上明細"), 8);
        assert_eq!(display_width("ｱｲ"), 2); // halfwidth katakana
        assert_eq!(display_width("ＡＢ한글"), 8);
    }

    #[test]
    fn default_writer_keeps_the_minimal_layout() {
        let (dir, path) = temp_path("default");
        let mut writer = XlsxStreamWriter::create(&path).unwrap();
        writer.append_row(&[Variant::Integer(1)]).unwrap();
        writer.finish().unwrap();
        let sheet = read_part(&path, "xl/worksheets/sheet1.xml");
        assert!(
            sheet.ends_with(
                "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"
            ),
            "{sheet}"
        );
        assert!(read_part(&path, "xl/workbook.xml").contains("<sheet name=\"Sheet1\""));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn dropping_an_unfinished_writer_leaves_no_file() {
        let dir = std::env::temp_dir().join(format!("elixcee-stream-drop-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.xlsx");
        let mut writer = XlsxStreamWriter::create(path.to_str().unwrap()).unwrap();
        writer.append_row(&[Variant::Integer(1)]).unwrap();
        drop(writer);
        assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 0);
        std::fs::remove_dir_all(&dir).unwrap();
    }
}

#[cfg(test)]
mod more_tests {
    use super::*;
    use crate::vm::ExcelError;

    fn cell_xml(value: &Variant) -> String {
        let mut out = Vec::new();
        push_cell(&mut out, b"C3", 0, value);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn dates_errors_and_other_values() {
        assert_eq!(
            cell_xml(&Variant::Date(45000)),
            "<c r=\"C3\"><v>45000</v></c>"
        );
        assert_eq!(cell_xml(&Variant::Null), "");
        assert_eq!(
            cell_xml(&Variant::Error(ExcelError::NA)),
            "<c r=\"C3\" t=\"e\"><v>#N/A</v></c>"
        );
        assert_eq!(
            cell_xml(&Variant::Str("\"q\" > x".into())),
            "<c r=\"C3\" t=\"inlineStr\"><is><t xml:space=\"preserve\">&quot;q&quot; &gt; x</t></is></c>"
        );
        assert!(cell_xml(&Variant::Array(vec![Variant::Integer(1)].into())).contains("inlineStr"));
    }

    #[test]
    fn writer_limits_and_both_finishes() {
        let dir = std::env::temp_dir().join(format!("elixcee-stream-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        for fast in [false, true] {
            let path = dir.join(format!("s{fast}.xlsx"));
            let path = path.to_str().unwrap();
            let mut writer = XlsxStreamWriter::create(path).unwrap();
            let too_wide = vec![Variant::Integer(1); MAX_COLUMNS + 1];
            assert!(
                writer
                    .append_row(&too_wide)
                    .unwrap_err()
                    .contains("columns")
            );
            writer
                .append_row(&[
                    Variant::Date(45000),
                    Variant::Null,
                    Variant::Error(ExcelError::Value),
                ])
                .unwrap();
            assert_eq!(writer.row_count(), 1);
            if fast {
                writer.finish_fast().unwrap()
            } else {
                writer.finish().unwrap()
            }
            let sheets = crate::reader::read_workbook(path).unwrap();
            assert_eq!(sheets[0].cells.len(), 2, "{fast}");
        }
        let _ = std::fs::remove_dir_all(&dir);
    }
}
