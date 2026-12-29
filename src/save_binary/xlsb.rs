//! The `.xlsb` package ([MS-XLSB]): a ZIP of record streams.

use std::io::{Cursor, Write};

use super::formula::Biff;
use super::*;
use crate::zip_out::{self, Method, SHEET_CHUNK_BYTES, ZipOut};

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// Appends one record: a 1- or 2-byte type, a 1- to 4-byte length, the body.
fn record(out: &mut Vec<u8>, kind: u16, body: &[u8]) {
    if kind < 0x80 {
        out.push(kind as u8);
    } else {
        out.extend_from_slice(&[(kind & 0x7F) as u8 | 0x80, (kind >> 7) as u8]);
    }
    let mut length = body.len();
    loop {
        let byte = (length & 0x7F) as u8;
        length >>= 7;
        out.push(if length == 0 { byte } else { byte | 0x80 });
        if length == 0 {
            break;
        }
    }
    out.extend_from_slice(body);
}

fn put_u32(out: &mut Vec<u8>, value: u32) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn put_text(out: &mut Vec<u8>, text: &str) {
    // The count goes first; patch it once the units are written.
    let at = out.len();
    put_u32(out, 0);
    let mut units = 0u32;
    for unit in text.encode_utf16() {
        out.extend_from_slice(&unit.to_le_bytes());
        units += 1;
    }
    out[at..at + 4].copy_from_slice(&units.to_le_bytes());
}

/// A record holding just a count, then the records it counts, then its end.
fn list(out: &mut Vec<u8>, begin: u16, count: usize, body: &[u8]) {
    record(out, begin, &(count as u32).to_le_bytes());
    out.extend_from_slice(body);
    record(out, begin + 1, &[]);
}

#[derive(Default)]
struct Strings<'a> {
    ids: HashMap<&'a str, u32>,
    order: Vec<&'a str>,
    uses: u32,
}

impl<'a> Strings<'a> {
    fn id(&mut self, text: &'a str) -> u32 {
        self.uses += 1;
        *self.ids.entry(text).or_insert_with(|| {
            self.order.push(text);
            (self.order.len() - 1) as u32
        })
    }

    fn part(&self) -> Vec<u8> {
        let mut out = Vec::new();
        let mut head = Vec::new();
        put_u32(&mut head, self.uses);
        put_u32(&mut head, self.order.len() as u32);
        record(&mut out, 159, &head);
        for text in &self.order {
            let mut body = vec![0];
            put_text(&mut body, text);
            record(&mut out, 19, &body);
        }
        record(&mut out, 160, &[]);
        out
    }
}

/// A color record: automatic-or-theme bytes replaced by plain RGB.
fn color_record(color: [u8; 3]) -> [u8; 8] {
    let [r, g, b] = color;
    [0x05, 0, 0, 0, r, g, b, 0xFF]
}

fn font_record(font: &crate::reader::Font, default: bool) -> Vec<u8> {
    let flags = u16::from(font.italic) << 1 | u16::from(font.strike) << 3;
    let mut body = Vec::new();
    for value in [font.height, flags, if font.bold { 700 } else { 400 }, 0] {
        body.extend_from_slice(&value.to_le_bytes());
    }
    body.extend_from_slice(&[u8::from(font.underline), 2, 0, 0]);
    match font.color {
        Some(color) => body.extend_from_slice(&color_record(color)),
        // The theme's text color.
        None => body.extend_from_slice(&[0x07, 0x01, 0, 0, 0, 0, 0, 0xFF]),
    }
    body.push(if default && font.name == "Calibri" {
        2
    } else {
        0
    });
    put_text(&mut body, &font.name);
    body
}

/// The position of `value` in `table`, added if new.
fn intern<T: PartialEq + Clone>(table: &mut Vec<T>, value: &T) -> u16 {
    let at = table.iter().position(|known| known == value);
    at.unwrap_or_else(|| {
        table.push(value.clone());
        table.len() - 1
    }) as u16
}

fn styles_part(book: &Book<'_>) -> Vec<u8> {
    const FIRST_CUSTOM_FORMAT: u16 = 164;
    let formats = &book.formats;
    let mut out = Vec::new();
    record(&mut out, 278, &[]);

    if !formats.is_empty() {
        let mut body = Vec::new();
        for (n, code) in formats.iter().enumerate() {
            let mut format = (FIRST_CUSTOM_FORMAT + n as u16).to_le_bytes().to_vec();
            put_text(&mut format, code);
            record(&mut body, 44, &format);
        }
        list(&mut out, 615, formats.len(), &body);
    }

    let mut fonts = vec![book.xfs[0].1.font.clone()];
    let mut fills: Vec<Option<[u8; 3]>> = Vec::new();
    let mut borders = vec![CellFormat::default().borders];
    let indexes: Vec<(u16, u16, u16)> = book
        .xfs
        .iter()
        .map(|(_, style)| {
            (
                intern(&mut fonts, &style.font),
                // Two fixed fills come first: none and 12.5% gray.
                style
                    .fill
                    .map_or(0, |_| intern(&mut fills, &style.fill) + 2),
                intern(&mut borders, &style.borders),
            )
        })
        .collect();

    let mut body = Vec::new();
    for (n, font) in fonts.iter().enumerate() {
        record(&mut body, 43, &font_record(font, n == 0));
    }
    list(&mut out, 611, fonts.len(), &body);

    body.clear();
    let solid = fills.iter().map(|&color| (1u32, color));
    for (pattern, color) in [(0u32, None), (17, None)].into_iter().chain(solid) {
        let mut fill = Vec::new();
        put_u32(&mut fill, pattern);
        match color {
            Some(color) => fill.extend_from_slice(&color_record(color)),
            None => fill.extend_from_slice(&[0x03, 0x40, 0, 0, 0, 0, 0, 0xFF]),
        }
        fill.extend_from_slice(&[0x03, 0x41, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF]);
        fill.resize(68, 0);
        record(&mut body, 45, &fill);
    }
    list(&mut out, 603, fills.len() + 2, &body);

    body.clear();
    for edges in &borders {
        let [left, right, top, bottom] = *edges;
        let mut border = vec![0u8];
        for edge in [top, bottom, left, right, crate::reader::Edge::default()] {
            border.extend_from_slice(&[edge.line, 0]);
            match edge.color.filter(|_| edge.line != 0) {
                Some(color) => border.extend_from_slice(&color_record(color)),
                None => border.extend_from_slice(&[1, 0, 0, 0, 0, 0, 0, 0]),
            }
        }
        record(&mut body, 46, &border);
    }
    list(&mut out, 613, borders.len(), &body);

    // Parent, number format, font, fill, border, rotation and indent,
    // alignment and protection, which attributes apply.
    let xf =
        |values: [u16; 8]| -> Vec<u8> { values.iter().flat_map(|v| v.to_le_bytes()).collect() };
    body.clear();
    record(&mut body, 47, &xf([0xFFFF, 0, 0, 0, 0, 0, 0x1010, 0]));
    list(&mut out, 626, 1, &body);

    body.clear();
    let plain = CellFormat::default();
    for ((format, style), &(font, fill, border)) in book.xfs.iter().zip(&indexes) {
        let number = match *format {
            0 => 0,
            n => FIRST_CUSTOM_FORMAT + n - 1,
        };
        let align = u16::from(style.horizontal)
            | u16::from(style.vertical.unwrap_or(2)) << 3
            | u16::from(style.wrap) << 6
            | 0x1000;
        let aligned = style.horizontal != 0 || style.vertical.is_some() || style.wrap;
        let used = u16::from(*format != 0)
            | u16::from(font != 0) << 1
            | u16::from(aligned) << 2
            | u16::from(style.borders != plain.borders) << 3
            | u16::from(style.fill.is_some()) << 4;
        let indent = u16::from(style.indent) << 8;
        record(
            &mut body,
            47,
            &xf([0, number, font, fill, border, indent, align, used]),
        );
    }
    list(&mut out, 617, book.xfs.len(), &body);

    let mut normal = Vec::new();
    put_u32(&mut normal, 0); // its style XF
    normal.extend_from_slice(&[1, 0, 0, 0xFF]); // built in: Normal
    put_text(&mut normal, "Normal");
    body.clear();
    record(&mut body, 48, &normal);
    list(&mut out, 619, 1, &body);

    record(&mut out, 279, &[]);
    out
}

fn sheet_part<'a>(
    sheet: &Sheet<'a>,
    active: bool,
    sheet_names: &[&str],
    strings: &mut Strings<'a>,
    extern_sheets: &mut Vec<(usize, usize)>,
) -> Vec<u8> {
    let mut out = Vec::new();
    record(&mut out, 129, &[]);

    // The used range.
    let rows = sheet.cells.keys().map(|&(r, _)| r);
    let cols = sheet.cells.keys().map(|&(_, c)| c);
    let mut dimension = Vec::new();
    for value in [
        rows.clone().min(),
        rows.max(),
        cols.clone().min(),
        cols.max(),
    ] {
        put_u32(&mut dimension, value.unwrap_or(1) - 1);
    }
    record(&mut out, 148, &dimension);

    record(&mut out, 133, &[]);
    let mut view = vec![0u8; 30];
    view[0] = if active { 0xDC } else { 0x9C };
    view[1] = 0x03;
    view[14] = 0x40;
    view[18] = 100;
    record(&mut out, 137, &view);
    record(&mut out, 138, &[]);
    record(&mut out, 134, &[]);

    let mut format_info = Vec::new();
    put_u32(&mut format_info, u32::MAX);
    for value in [8u16, 300, 0, 0] {
        format_info.extend_from_slice(&value.to_le_bytes());
    }
    record(&mut out, 485, &format_info);

    if !sheet.columns.is_empty() {
        record(&mut out, 390, &[]);
        for column in &sheet.columns {
            let mut body = Vec::new();
            put_u32(&mut body, column.first - 1);
            put_u32(&mut body, column.last - 1);
            let width = column.width.unwrap_or(8.43).clamp(0.0, 255.0);
            put_u32(&mut body, (width * 256.0).round() as u32);
            put_u32(&mut body, u32::from(column.xf));
            let flags = u16::from(column.hidden) | if column.width.is_some() { 2 } else { 0 };
            body.extend_from_slice(&flags.to_le_bytes());
            record(&mut out, 60, &body);
        }
        record(&mut out, 391, &[]);
    }

    record(&mut out, 145, &[]);
    // A row header names the columns its cells span, per block of 1024.
    let mut row_spans: BTreeMap<u32, Vec<(u32, u32)>> = BTreeMap::new();
    for &(row, col) in sheet.cells.keys() {
        let spans = row_spans.entry(row).or_default();
        match spans.last_mut() {
            Some((_, last)) if (*last - 1) / 1024 == (col - 1) / 1024 => *last = col,
            _ => spans.push((col, col)),
        }
    }
    // Rows with cells or settings, each header before its cells.
    let mut row_numbers: Vec<u32> = row_spans.keys().chain(sheet.rows.keys()).copied().collect();
    row_numbers.sort_unstable();
    row_numbers.dedup();
    let row_header = |out: &mut Vec<u8>, row: u32| {
        let info = sheet.rows.get(&row).copied().unwrap_or_default();
        let spans = row_spans.get(&row).map_or(&[][..], Vec::as_slice);
        let mut header = Vec::new();
        put_u32(&mut header, row - 1);
        put_u32(&mut header, u32::from(info.xf));
        let height = (info.height.unwrap_or(15.0).clamp(0.0, 409.0) * 20.0).round() as u16;
        header.extend_from_slice(&height.to_le_bytes());
        let mut flags = if info.hidden { 0x10 } else { 0 };
        flags |= if info.height.is_some() { 0x20 } else { 0 };
        flags |= if info.xf != 0 { 0x40 } else { 0 };
        header.extend_from_slice(&[0, flags, 0]);
        put_u32(&mut header, spans.len() as u32);
        for &(first, last) in spans {
            put_u32(&mut header, first - 1);
            put_u32(&mut header, last - 1);
        }
        record(out, 0, &header);
    };
    let mut pending = row_numbers.into_iter().peekable();
    let mut current = 0;
    let mut body = Vec::new();
    for (&(row, col), &(content, format)) in &sheet.cells {
        if row != current {
            current = row;
            while let Some(next) = pending.next_if(|&next| next <= row) {
                row_header(&mut out, next);
            }
        }
        body.clear();
        put_u32(&mut body, col - 1);
        put_u32(&mut body, u32::from(format));
        let Some(content) = content else {
            record(&mut out, 1, &body);
            continue;
        };
        let tokens = content
            .formula
            .as_deref()
            .and_then(|text| formula::encode(Biff::Xlsb, text, sheet_names, extern_sheets));
        // The record of a constant; a formula's is 8 to 11 in the same order.
        let kind: u16 = match &content.value {
            Variant::Integer(n) => {
                body.extend_from_slice(&(*n as f64).to_le_bytes());
                5
            }
            Variant::Float(f) if f.is_finite() => {
                body.extend_from_slice(&f.to_le_bytes());
                5
            }
            Variant::Date(serial) => {
                body.extend_from_slice(&(*serial as f64).to_le_bytes());
                5
            }
            Variant::Boolean(b) => {
                body.push(u8::from(*b));
                4
            }
            Variant::Error(error) => {
                body.push(error_code(error.as_str()));
                3
            }
            Variant::Float(_) => {
                body.push(error_code("#NUM!"));
                3
            }
            Variant::Str(text) => {
                if tokens.is_some() {
                    put_text(&mut body, text);
                    6
                } else {
                    put_u32(&mut body, strings.id(text));
                    7
                }
            }
            // A formula without a result yet, or nothing to keep.
            _ => {
                if tokens.is_none() {
                    continue;
                }
                put_text(&mut body, "");
                6
            }
        };
        let kind = match (kind, &tokens) {
            (_, None) => kind,
            (6, _) => 8,
            (5, _) => 9,
            (4, _) => 10,
            _ => 11,
        };
        if let Some(rgce) = tokens {
            // Recalculate a formula that has no result yet on load.
            let flags: u16 = if matches!(content.value, Variant::Empty) {
                2
            } else {
                0
            };
            body.extend_from_slice(&flags.to_le_bytes());
            put_u32(&mut body, rgce.len() as u32);
            body.extend_from_slice(&rgce);
            put_u32(&mut body, 0); // no extra data
        }
        record(&mut out, kind, &body);
    }
    for row in pending {
        row_header(&mut out, row);
    }
    record(&mut out, 146, &[]);

    if !sheet.merges.is_empty() {
        let mut body = Vec::new();
        for &((top, left), (bottom, right)) in &sheet.merges {
            let mut range = Vec::new();
            for value in [top, bottom, left, right] {
                put_u32(&mut range, value - 1);
            }
            record(&mut body, 176, &range);
        }
        record(&mut out, 177, &(sheet.merges.len() as u32).to_le_bytes());
        out.extend_from_slice(&body);
        record(&mut out, 178, &[]);
    }

    record(&mut out, 130, &[]);
    out
}

fn error_code(text: &str) -> u8 {
    match text {
        "#NULL!" => 0x00,
        "#DIV/0!" => 0x07,
        "#VALUE!" => 0x0F,
        "#REF!" => 0x17,
        "#NAME?" => 0x1D,
        "#NUM!" => 0x24,
        _ => 0x2A,
    }
}

fn workbook_part(
    book: &Book<'_>,
    extern_sheets: &[(usize, usize)],
    defined: &[Vec<u8>],
) -> Vec<u8> {
    let mut out = Vec::new();
    record(&mut out, 131, &[]);

    let mut properties = Vec::new();
    put_u32(&mut properties, 0x0001_0020 | u32::from(book.date1904));
    put_u32(&mut properties, 124_226);
    put_text(&mut properties, "");
    record(&mut out, 153, &properties);

    record(&mut out, 135, &[]);
    let mut view = Vec::new();
    // Window position and size, tab bar ratio, first and active tab.
    for value in [0, 0, 28_800, 15_000, 600, 0, book.active_sheet() as u32] {
        put_u32(&mut view, value);
    }
    view.push(0x78); // show scroll bars and tabs
    record(&mut out, 158, &view);
    record(&mut out, 136, &[]);

    record(&mut out, 143, &[]);
    for (n, sheet) in book.sheets.iter().enumerate() {
        let mut bundle = Vec::new();
        put_u32(&mut bundle, sheet.state);
        put_u32(&mut bundle, n as u32 + 1);
        put_text(&mut bundle, &format!("rId{}", n + 1));
        put_text(&mut bundle, &sheet.name);
        record(&mut out, 156, &bundle);
    }
    record(&mut out, 144, &[]);

    if !extern_sheets.is_empty() {
        record(&mut out, 353, &[]);
        record(&mut out, 357, &[]); // this workbook
        let mut body = Vec::new();
        put_u32(&mut body, extern_sheets.len() as u32);
        for &(first, last) in extern_sheets {
            for value in [0, first as u32, last as u32] {
                put_u32(&mut body, value);
            }
        }
        record(&mut out, 362, &body);
        record(&mut out, 354, &[]);
    }
    for body in defined {
        record(&mut out, 39, body);
    }

    record(&mut out, 132, &[]);
    out
}

pub(super) fn workbook_bytes(book: &Book<'_>) -> Result<Vec<u8>, String> {
    let names: Vec<&str> = book.sheets.iter().map(|s| s.name.as_str()).collect();
    let mut strings = Strings::default();
    let mut extern_sheets = Vec::new();

    let mut content_types = String::from(concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
        r#"<Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>"#,
        r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
        r#"<Default Extension="xml" ContentType="application/xml"/>"#,
        r#"<Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/>"#,
        r#"<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>"#,
    ));
    let mut workbook_rels = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    );
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    for (n, sheet) in book.sheets.iter().enumerate() {
        let number = n + 1;
        content_types.push_str(&format!(
            "<Override PartName=\"/xl/worksheets/sheet{number}.bin\" \
             ContentType=\"application/vnd.ms-excel.worksheet\"/>"
        ));
        workbook_rels.push_str(&format!(
            "<Relationship Id=\"rId{number}\" Type=\"{RELATIONSHIPS}/worksheet\" \
             Target=\"worksheets/sheet{number}.bin\"/>"
        ));
        let part = sheet_part(
            sheet,
            n == book.active_sheet(),
            &names,
            &mut strings,
            &mut extern_sheets,
        );
        parts.push((format!("xl/worksheets/sheet{number}.bin"), part));
    }
    content_types.push_str("</Types>");
    // Names are encoded before the workbook part: they may add sheet spans.
    let mut defined = Vec::new();
    for (name, local, text) in &book.names {
        let Some(rgce) = formula::encode_name(Biff::Xlsb, text, &names, &mut extern_sheets) else {
            continue;
        };
        let mut body = Vec::new();
        put_u32(&mut body, 0);
        body.push(0);
        put_u32(&mut body, local.map_or(u32::MAX, |n| n as u32));
        put_text(&mut body, name);
        put_u32(&mut body, rgce.len() as u32);
        body.extend_from_slice(&rgce);
        put_u32(&mut body, 0); // no extra data
        put_u32(&mut body, u32::MAX); // no comment
        defined.push(body);
    }
    let next = book.sheets.len() + 1;
    workbook_rels.push_str(&format!(
        "<Relationship Id=\"rId{next}\" Type=\"{RELATIONSHIPS}/styles\" Target=\"styles.bin\"/>\
         <Relationship Id=\"rId{}\" Type=\"{RELATIONSHIPS}/sharedStrings\" \
         Target=\"sharedStrings.bin\"/></Relationships>",
        next + 1
    ));
    let root_rels = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
         <Relationship Id=\"rId1\" Type=\"{RELATIONSHIPS}/officeDocument\" \
         Target=\"xl/workbook.bin\"/></Relationships>"
    );

    let mut all = vec![
        (
            "[Content_Types].xml".to_string(),
            content_types.into_bytes(),
        ),
        ("_rels/.rels".to_string(), root_rels.into_bytes()),
        (
            "xl/workbook.bin".to_string(),
            workbook_part(book, &extern_sheets, &defined),
        ),
        (
            "xl/_rels/workbook.bin.rels".to_string(),
            workbook_rels.into_bytes(),
        ),
        ("xl/styles.bin".to_string(), styles_part(book)),
        ("xl/sharedStrings.bin".to_string(), strings.part()),
    ];
    all.append(&mut parts);

    zip_parts(&all).map_err(|e| e.to_string())
}

/// Parts at least this large are deflated on helper threads.
const PARALLEL_PART_BYTES: usize = 1024 * 1024;
/// Level of the small parts, and of large ones (the level the `.xlsx` writer
/// gives large sheets: much faster than 6 for a somewhat larger file).
const LEVEL: u32 = 6;
const LARGE_PART_LEVEL: u32 = 3;

fn zip_parts(parts: &[(String, Vec<u8>)]) -> std::io::Result<Vec<u8>> {
    let mut zip = ZipOut::new(Cursor::new(Vec::<u8>::new()));
    for (name, data) in parts {
        if cfg!(not(target_family = "wasm")) && data.len() >= PARALLEL_PART_BYTES {
            let mut entry = zip.start_parallel(
                name,
                LARGE_PART_LEVEL,
                zip_out::deflate_threads(),
                SHEET_CHUNK_BYTES,
            )?;
            entry.write_all(data)?;
            zip = entry.finish()?;
        } else {
            zip.start_file(name, Method::Deflated(LEVEL))?;
            zip.write_all(data)?;
        }
    }
    Ok(zip.finish()?.into_inner())
}
