//! The `.xlsb` package ([MS-XLSB]): a ZIP of record streams.

use std::io::{Cursor, Write};

use zip::CompressionMethod;
use zip::write::ZipWriter;

use super::formula::Biff;
use super::*;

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
    let units: Vec<u16> = text.encode_utf16().collect();
    put_u32(out, units.len() as u32);
    out.extend(units.iter().flat_map(|u| u.to_le_bytes()));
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

fn styles_part(formats: &[String]) -> Vec<u8> {
    const FIRST_CUSTOM_FORMAT: u16 = 164;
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

    // One font: 11pt Calibri.
    let mut font = Vec::new();
    for value in [220u16, 0, 400, 0] {
        font.extend_from_slice(&value.to_le_bytes());
    }
    font.extend_from_slice(&[0, 2, 0, 0]); // underline, family, charset
    font.extend_from_slice(&[0x07, 0x01, 0, 0, 0, 0, 0, 0xFF]); // theme text colour
    font.push(2); // minor scheme font
    put_text(&mut font, "Calibri");
    let mut body = Vec::new();
    record(&mut body, 43, &font);
    list(&mut out, 611, 1, &body);

    // The two fills every workbook has: none and 12.5% gray.
    body.clear();
    for pattern in [0u32, 17] {
        let mut fill = Vec::new();
        put_u32(&mut fill, pattern);
        fill.extend_from_slice(&[0x03, 0x40, 0, 0, 0, 0, 0, 0xFF]);
        fill.extend_from_slice(&[0x03, 0x41, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF]);
        fill.resize(68, 0);
        record(&mut body, 45, &fill);
    }
    list(&mut out, 603, 2, &body);

    // One border with no lines.
    let mut border = vec![0u8];
    for _ in 0..5 {
        border.extend_from_slice(&[0, 0, 1, 0, 0, 0, 0, 0, 0, 0]);
    }
    body.clear();
    record(&mut body, 46, &border);
    list(&mut out, 613, 1, &body);

    // parent, number format, font, fill, border, rotation, indent,
    // alignment/protection, which attributes apply.
    let xf = |parent: u16, format: u16| {
        let mut xf = Vec::with_capacity(16);
        for value in [parent, format, 0, 0, 0, 0, 0x1010, u16::from(format != 0)] {
            xf.extend_from_slice(&value.to_le_bytes());
        }
        xf
    };
    body.clear();
    record(&mut body, 47, &xf(0xFFFF, 0));
    list(&mut out, 626, 1, &body);

    body.clear();
    record(&mut body, 47, &xf(0, 0));
    for n in 0..formats.len() {
        record(&mut body, 47, &xf(0, FIRST_CUSTOM_FORMAT + n as u16));
    }
    list(&mut out, 617, formats.len() + 1, &body);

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
    let mut current = 0;
    for (&(row, col), &(content, format)) in &sheet.cells {
        if row != current {
            current = row;
            let spans = &row_spans[&row];
            let mut header = Vec::new();
            put_u32(&mut header, row - 1);
            put_u32(&mut header, 0);
            header.extend_from_slice(&300u16.to_le_bytes()); // 15pt high
            header.extend_from_slice(&[0, 0, 0]);
            put_u32(&mut header, spans.len() as u32);
            for &(first, last) in spans {
                put_u32(&mut header, first - 1);
                put_u32(&mut header, last - 1);
            }
            record(&mut out, 0, &header);
        }
        let mut body = Vec::new();
        put_u32(&mut body, col - 1);
        put_u32(&mut body, u32::from(format));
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

fn workbook_part(book: &Book<'_>, extern_sheets: &[(usize, usize)]) -> Vec<u8> {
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
            workbook_part(book, &extern_sheets),
        ),
        (
            "xl/_rels/workbook.bin.rels".to_string(),
            workbook_rels.into_bytes(),
        ),
        ("xl/styles.bin".to_string(), styles_part(&book.formats)),
        ("xl/sharedStrings.bin".to_string(), strings.part()),
    ];
    all.append(&mut parts);

    let mut zip = ZipWriter::new(Cursor::new(Vec::<u8>::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for (name, data) in &all {
        zip.start_file(name.as_str(), options)
            .map_err(|e| e.to_string())?;
        zip.write_all(data).map_err(|e| e.to_string())?;
    }
    Ok(zip.finish().map_err(|e| e.to_string())?.into_inner())
}
