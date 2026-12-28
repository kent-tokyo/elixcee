//! The `.xls` Workbook stream ([MS-XLS], BIFF8).

use super::formula::Biff;
use super::*;

const MAX_ROWS: u32 = 65_536;
const MAX_COLUMNS: u32 = 256;
/// The longest record body; longer data goes on in `CONTINUE` records.
const MAX_BODY: usize = 8224;
/// The index of the default cell format, after the 15 style formats.
const DEFAULT_XF: u16 = 15;
const FIRST_CUSTOM_FORMAT: u16 = 164;
/// Excel's limit on cell formats.
const MAX_XF: usize = 4050;
const MERGES_PER_RECORD: usize = 1027;

const CONTINUE: u16 = 0x003C;
const EOF: u16 = 0x000A;

fn record(out: &mut Vec<u8>, kind: u16, body: &[u8]) {
    debug_assert!(body.len() <= MAX_BODY);
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&(body.len() as u16).to_le_bytes());
    out.extend_from_slice(body);
}

fn words(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn put_u32(out: &mut Vec<u8>, value: u32) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn bof(out: &mut Vec<u8>, kind: u16) {
    // Version BIFF8, substream type, build, year, history, lowest version.
    let mut body = words(&[0x0600, kind, 0x0DBB, 0x07CC]);
    put_u32(&mut body, 0);
    put_u32(&mut body, 6);
    record(out, 0x0809, &body);
}

/// A record (and its `CONTINUE`s) of strings, each a 16-bit length, a flag
/// byte and UTF-16 characters. A string's header stays in one record; its
/// characters may run on, after a new flag byte.
struct Continued {
    kind: u16,
    body: Vec<u8>,
}

impl Continued {
    fn flush(&mut self, out: &mut Vec<u8>) {
        record(out, self.kind, &self.body);
        self.kind = CONTINUE;
        self.body.clear();
    }

    fn string(&mut self, out: &mut Vec<u8>, text: &str) {
        let units: Vec<u16> = text.encode_utf16().collect();
        if self.body.len() + 5 > MAX_BODY {
            self.flush(out);
        }
        self.body
            .extend_from_slice(&(units.len() as u16).to_le_bytes());
        self.body.push(1);
        for unit in units {
            if self.body.len() + 2 > MAX_BODY {
                self.flush(out);
                self.body.push(1);
            }
            self.body.extend_from_slice(&unit.to_le_bytes());
        }
    }
}

/// A one-byte-length string.
fn short_string(out: &mut Vec<u8>, text: &str) {
    let units: Vec<u16> = text.encode_utf16().take(255).collect();
    out.extend_from_slice(&[units.len() as u8, 1]);
    out.extend(units.iter().flat_map(|u| u.to_le_bytes()));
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
}

fn check_size(sheet: &Sheet<'_>) -> Result<(), String> {
    let last_cell = sheet.cells.keys().map(|&(r, c)| (r, c));
    let last_merge = sheet.merges.iter().map(|&(_, end)| end);
    for (row, col) in last_cell.chain(last_merge) {
        if row > MAX_ROWS || col > MAX_COLUMNS {
            return Err(format!(
                "sheet '{}' goes past row {MAX_ROWS} or column {MAX_COLUMNS}, the limits of \
                 .xls; save as .xlsx or .xlsb",
                sheet.name
            ));
        }
    }
    Ok(())
}

fn sheet_stream<'a>(
    sheet: &Sheet<'a>,
    active: bool,
    sheet_names: &[&str],
    strings: &mut Strings<'a>,
    extern_sheets: &mut Vec<(usize, usize)>,
) -> Vec<u8> {
    let mut out = Vec::new();
    bof(&mut out, 0x0010);

    // The used range, with the ends one past the last.
    let rows = sheet.cells.keys().map(|&(r, _)| r);
    let cols = sheet.cells.keys().map(|&(_, c)| c);
    let mut dimensions = Vec::new();
    put_u32(&mut dimensions, rows.clone().min().map_or(0, |r| r - 1));
    put_u32(&mut dimensions, rows.max().unwrap_or(0));
    dimensions.extend(words(&[
        cols.clone().min().map_or(0, |c| c - 1) as u16,
        cols.max().unwrap_or(0) as u16,
        0,
    ]));
    record(&mut out, 0x0200, &dimensions);

    for (&(row, col), &(content, format)) in &sheet.cells {
        let xf = DEFAULT_XF + format;
        let mut body = words(&[(row - 1) as u16, (col - 1) as u16, xf]);
        let tokens = content
            .formula
            .as_deref()
            .and_then(|text| formula::encode(Biff::Biff8, text, sheet_names, extern_sheets));
        let number = match content.value {
            Variant::Integer(n) => Some(n as f64),
            Variant::Float(f) if f.is_finite() => Some(f),
            Variant::Date(serial) => Some(serial as f64),
            _ => None,
        };
        let error = match &content.value {
            Variant::Error(e) => Some(error_code(e.as_str())),
            Variant::Float(f) if !f.is_finite() => Some(error_code("#NUM!")),
            _ => None,
        };

        let Some(rgce) = tokens else {
            if let Some(number) = number {
                body.extend_from_slice(&number.to_le_bytes());
                record(&mut out, 0x0203, &body);
            } else if let Some(code) = error {
                body.extend_from_slice(&[code, 1]);
                record(&mut out, 0x0205, &body);
            } else if let Variant::Boolean(b) = content.value {
                body.extend_from_slice(&[u8::from(b), 0]);
                record(&mut out, 0x0205, &body);
            } else if let Variant::Str(text) = &content.value {
                put_u32(&mut body, strings.id(text));
                record(&mut out, 0x00FD, &body);
            }
            continue;
        };

        // The cached result: a number, or a type byte marked by 0xFFFF.
        let special = |kind: u8, value: u8| [kind, 0, value, 0, 0, 0, 0xFF, 0xFF];
        let mut text_result = None;
        let result = if let Some(number) = number {
            number.to_le_bytes()
        } else if let Some(code) = error {
            special(2, code)
        } else {
            match &content.value {
                Variant::Boolean(b) => special(1, u8::from(*b)),
                Variant::Str(text) if !text.is_empty() => {
                    text_result = Some(&**text);
                    special(0, 0)
                }
                _ => special(3, 0), // empty text
            }
        };
        body.extend_from_slice(&result);
        // Recalculate a formula that has no result yet on load.
        let flags = if matches!(content.value, Variant::Empty) {
            2
        } else {
            0
        };
        body.extend(words(&[flags, 0, 0, rgce.len() as u16]));
        body.extend_from_slice(&rgce);
        record(&mut out, 0x0006, &body);
        if let Some(text) = text_result {
            let mut string = Continued {
                kind: 0x0207,
                body: Vec::new(),
            };
            string.string(&mut out, text);
            string.flush(&mut out);
        }
    }

    // Window settings: grid lines, headings and zeros shown; the active tab
    // is also selected.
    let mut window = words(&[if active { 0x06B6 } else { 0x00B6 }, 0, 0]);
    put_u32(&mut window, 0x40);
    window.extend(words(&[0, 0, 0, 0]));
    record(&mut out, 0x023E, &window);

    for merges in sheet.merges.chunks(MERGES_PER_RECORD) {
        let mut body = words(&[merges.len() as u16]);
        for &((top, left), (bottom, right)) in merges {
            body.extend(words(&[
                (top - 1) as u16,
                (bottom - 1) as u16,
                (left - 1) as u16,
                (right - 1) as u16,
            ]));
        }
        record(&mut out, 0x00E5, &body);
    }

    record(&mut out, EOF, &[]);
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

/// The globals substream up to the sheet list.
fn globals_head(book: &Book<'_>, template: bool) -> Result<Vec<u8>, String> {
    if book.formats.len() + usize::from(DEFAULT_XF) >= MAX_XF {
        return Err("too many number formats for .xls".to_string());
    }
    let mut out = Vec::new();
    bof(&mut out, 0x0005);
    if template {
        record(&mut out, 0x0060, &[]);
    }
    record(&mut out, 0x0042, &words(&[1200])); // UTF-16
    // Window position and size, flags, active and first tab, selected tabs,
    // tab bar ratio.
    let active = book.active_sheet() as u16;
    record(
        &mut out,
        0x003D,
        &words(&[0, 0, 28_800, 15_000, 0x38, active, 0, 1, 600]),
    );
    record(&mut out, 0x0022, &words(&[u16::from(book.date1904)]));

    // Five fonts, as Excel writes (index 4 is skipped): 11pt Calibri.
    let mut font = words(&[220, 0, 0x7FFF, 400, 0]);
    font.extend_from_slice(&[0, 2, 0, 0]);
    short_string(&mut font, "Calibri");
    for _ in 0..5 {
        record(&mut out, 0x0031, &font);
    }

    for (n, code) in book.formats.iter().enumerate() {
        let units: Vec<u16> = code.encode_utf16().take(255).collect();
        let mut body = words(&[FIRST_CUSTOM_FORMAT + n as u16, units.len() as u16]);
        body.push(1);
        body.extend(units.iter().flat_map(|u| u.to_le_bytes()));
        record(&mut out, 0x041E, &body);
    }

    // Font, number format, protection and parent, alignment (bottom),
    // rotation, indent, which attributes apply, borders and fill.
    let xf = |format: u16, flags: u16, used: u8| {
        let mut body = words(&[0, format, flags]);
        body.extend_from_slice(&[0x20, 0, 0, used]);
        put_u32(&mut body, 0);
        put_u32(&mut body, 0);
        body.extend(words(&[0x20C0]));
        body
    };
    for n in 0..DEFAULT_XF {
        record(
            &mut out,
            0x00E0,
            &xf(0, 0xFFF5, if n == 0 { 0 } else { 0xF4 }),
        );
    }
    record(&mut out, 0x00E0, &xf(0, 0x0001, 0));
    for n in 0..book.formats.len() {
        record(
            &mut out,
            0x00E0,
            &xf(FIRST_CUSTOM_FORMAT + n as u16, 0x0001, 0x04),
        );
    }
    // The built-in Normal style.
    record(&mut out, 0x0293, &[0, 0x80, 0, 0xFF]);
    Ok(out)
}

pub(super) fn workbook_bytes(book: &Book<'_>, template: bool) -> Result<Vec<u8>, String> {
    for sheet in &book.sheets {
        check_size(sheet)?;
    }
    let names: Vec<&str> = book.sheets.iter().map(|s| s.name.as_str()).collect();
    let mut strings = Strings::default();
    let mut extern_sheets = Vec::new();
    let sheets: Vec<Vec<u8>> = book
        .sheets
        .iter()
        .enumerate()
        .map(|(n, sheet)| {
            sheet_stream(
                sheet,
                n == book.active_sheet(),
                &names,
                &mut strings,
                &mut extern_sheets,
            )
        })
        .collect();

    // What follows the sheet list.
    let mut tail = Vec::new();
    if !extern_sheets.is_empty() {
        // This workbook, then the sheet spans the formulas use.
        record(&mut tail, 0x01AE, &words(&[names.len() as u16, 0x0401]));
        // Past one record the list goes on in CONTINUE records.
        let mut body = words(&[u16::try_from(extern_sheets.len())
            .map_err(|_| "too many sheet references for .xls".to_string())?]);
        for &(first, last) in &extern_sheets {
            body.extend(words(&[0, first as u16, last as u16]));
        }
        for (n, chunk) in body.chunks(MAX_BODY).enumerate() {
            record(&mut tail, if n == 0 { 0x0017 } else { CONTINUE }, chunk);
        }
    }
    let mut table = Continued {
        kind: 0x00FC,
        body: Vec::new(),
    };
    put_u32(&mut table.body, strings.uses);
    put_u32(&mut table.body, strings.order.len() as u32);
    for text in &strings.order {
        table.string(&mut tail, text);
    }
    table.flush(&mut tail);
    record(&mut tail, EOF, &[]);

    let mut out = globals_head(book, template)?;
    // Each BOUNDSHEET holds its sheet's position, after all the globals.
    let list_length: usize = names
        .iter()
        .map(|name| 4 + 8 + name.encode_utf16().count().min(255) * 2)
        .sum();
    let mut position = out.len() + list_length + tail.len();
    for (sheet, stream) in book.sheets.iter().zip(&sheets) {
        let mut body = Vec::new();
        put_u32(
            &mut body,
            u32::try_from(position).map_err(|_| "the workbook is too large for .xls")?,
        );
        body.extend_from_slice(&[sheet.state as u8, 0]);
        short_string(&mut body, &sheet.name);
        record(&mut out, 0x0085, &body);
        position += stream.len();
    }
    out.append(&mut tail);
    for stream in &sheets {
        out.extend_from_slice(stream);
    }
    cfb::single_stream("Workbook", out)
}
