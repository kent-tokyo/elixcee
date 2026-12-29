//! dBASE (`.dbf`), SYLK (`.slk`) and Data Interchange Format (`.dif`) output:
//! the active sheet's cached values.
//!
//! SYLK and DIF are written as UTF-8. A dBASE table takes its field names from
//! the first row, one record per row below it.

use super::*;

/// The most fields dBASE III allows in a record.
const MAX_FIELDS: u32 = 255;
/// The longest character field.
const MAX_CHARACTER: usize = 254;

/// A line break would end the record in these line-based formats.
fn one_line(text: &str) -> String {
    text.replace("\r\n", " ").replace(['\r', '\n'], " ")
}

pub(super) fn slk(sheet: &Sheet) -> String {
    let mut out = String::from("ID;PWXL;N;E\r\nP;PGeneral\r\n");
    let mut pictures: Vec<&str> = Vec::new();
    for code in sheet.formats.values() {
        if !code.eq_ignore_ascii_case("general") {
            pictures.push(code);
        }
    }
    pictures.sort_unstable();
    pictures.dedup();
    for code in &pictures {
        let code = one_line(code).replace(';', ";;");
        out.push_str(&format!("P;P{code}\r\n"));
    }
    let (rows, cols) = sheet.extent();
    out.push_str(&format!(
        "B;Y{rows};X{cols};D0 0 {} {}\r\n",
        rows.max(1) - 1,
        cols.max(1) - 1
    ));
    for (&(row, col), cell) in sheet.cells.iter() {
        if let Some(code) = sheet.formats.get(&(row, col))
            && let Ok(index) = pictures.binary_search(&code.as_str())
        {
            // `P0` is General.
            out.push_str(&format!("F;P{};FG0G;X{col};Y{row}\r\n", index + 1));
        }
        let value = match cell {
            SheetCell::Str(s) => format!("\"{}\"", one_line(s).replace(';', ";;")),
            SheetCell::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            SheetCell::Error(e) => e.as_str().to_string(),
            number => match number_text(number) {
                Some(number) => number,
                None => continue,
            },
        };
        out.push_str(&format!("C;Y{row};X{col};K{value}\r\n"));
    }
    out.push_str("E\r\n");
    out
}

pub(super) fn dif(sheet: &Sheet) -> String {
    let (rows, cols) = sheet.extent();
    let mut out = format!(
        "TABLE\r\n0,1\r\n\"elixcee\"\r\nVECTORS\r\n0,{cols}\r\n\"\"\r\nTUPLES\r\n0,{rows}\r\n\"\"\r\nDATA\r\n0,0\r\n\"\"\r\n"
    );
    for row in 1..=rows {
        out.push_str("-1,0\r\nBOT\r\n");
        for col in 1..=cols {
            let text =
                |text: &str| format!("1,0\r\n\"{}\"\r\n", one_line(text).replace('"', "\"\""));
            out.push_str(&match sheet.cells.get(&(row, col)) {
                None => text(""),
                Some(SheetCell::Str(s)) => text(s),
                Some(SheetCell::Bool(b)) => format!(
                    "0,{}\r\n{}\r\n",
                    u8::from(*b),
                    if *b { "TRUE" } else { "FALSE" }
                ),
                Some(SheetCell::Error(crate::types::ExcelError::NA)) => "0,0\r\nNA\r\n".into(),
                Some(SheetCell::Error(_)) => "0,0\r\nERROR\r\n".into(),
                Some(number) => match (sheet.date((row, col)), number_text(number)) {
                    // DIF has no date type.
                    (Some(date), _) => text(&date.replace('T', " ")),
                    (None, Some(number)) => format!("0,{number}\r\nV\r\n"),
                    (None, None) => text(""),
                },
            });
        }
    }
    out.push_str("-1,0\r\nEOD\r\n");
    out
}

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Character,
    Number,
    Date,
    Logical,
}

struct Field {
    name: Vec<u8>,
    kind: Kind,
    length: usize,
    decimals: usize,
}

/// The code page for the whole table and its header byte.
struct CodePage {
    language: u8,
    #[cfg(feature = "legacy-formats")]
    encoding: Option<&'static encoding_rs::Encoding>,
}

impl CodePage {
    /// Windows-1252 if it holds every text, else Shift_JIS, else UTF-8.
    fn for_texts(texts: &[Option<String>]) -> Self {
        #[cfg(feature = "legacy-formats")]
        for (language, encoding) in [
            (0x57, encoding_rs::WINDOWS_1252),
            (0x13, encoding_rs::SHIFT_JIS),
        ] {
            if texts
                .iter()
                .flatten()
                .all(|text| text.is_ascii() || !encoding.encode(text).2)
            {
                return Self {
                    language,
                    encoding: Some(encoding),
                };
            }
        }
        let ascii = texts.iter().flatten().all(|text| text.is_ascii());
        Self {
            language: if ascii { 0x57 } else { 0 },
            #[cfg(feature = "legacy-formats")]
            encoding: None,
        }
    }

    fn encode(&self, text: &str) -> Vec<u8> {
        #[cfg(feature = "legacy-formats")]
        if let Some(encoding) = self.encoding {
            return encoding.encode(text).0.into_owned();
        }
        text.as_bytes().to_vec()
    }
}

/// The most bytes of `text` within `limit` that end on a character.
fn prefix(page: &CodePage, text: &str, limit: usize) -> Vec<u8> {
    let mut out = Vec::new();
    for c in text.chars() {
        let bytes = page.encode(c.encode_utf8(&mut [0; 4]));
        if out.len() + bytes.len() > limit {
            break;
        }
        out.extend(bytes);
    }
    out
}

/// A `yyyy-mm-dd` cell as `yyyymmdd`; a time of day has no dBASE form.
fn dbf_date(sheet: &Sheet, position: (u32, u32)) -> Option<String> {
    let date = sheet.date(position)?;
    (date.len() == 10).then(|| date.replace('-', ""))
}

fn field(
    sheet: &Sheet,
    texts: &[Option<String>],
    page: &CodePage,
    col: u32,
    rows: u32,
    name: Vec<u8>,
) -> Result<Field, String> {
    let mut kind = None;
    let (mut length, mut decimals, mut digits) = (1, 0, 1);
    for row in 2..=rows {
        let position = (row, col);
        let Some(index) = sheet.cells.index_of(&position) else {
            continue;
        };
        let cell = &sheet.cells.0[index].1;
        let text = texts[index].as_deref().unwrap_or_default();
        let found = match cell {
            SheetCell::Bool(_) => Kind::Logical,
            SheetCell::Integer(_) | SheetCell::Float(_) if dbf_date(sheet, position).is_some() => {
                Kind::Date
            }
            SheetCell::Integer(_) | SheetCell::Float(_) if sheet.date(position).is_none() => {
                Kind::Number
            }
            _ => Kind::Character,
        };
        kind = Some(match kind {
            Some(kind) if kind != found => Kind::Character,
            _ => found,
        });
        // Only a number field uses these, and it holds no dates, so a
        // number's text is the number itself.
        if matches!(cell, SheetCell::Integer(_) | SheetCell::Float(_)) {
            let (whole, fraction) = text.split_once('.').unwrap_or((text, ""));
            digits = digits.max(whole.len());
            decimals = decimals.max(fraction.len());
        }
        length = length.max(if text.is_ascii() {
            text.len()
        } else {
            page.encode(text).len()
        });
    }
    let mut kind = kind.unwrap_or(Kind::Character);
    // A numeric field holds 20 characters.
    let number_length = digits + decimals + usize::from(decimals > 0);
    if kind == Kind::Number && number_length > 20 {
        kind = Kind::Character;
    }
    let (length, decimals) = match kind {
        Kind::Number => (number_length, decimals),
        Kind::Date => (8, 0),
        Kind::Logical => (1, 0),
        Kind::Character if length > MAX_CHARACTER => {
            return Err(format!(
                "column {} holds text longer than a .dbf field ({MAX_CHARACTER} bytes)",
                crate::a1::column_letters(col)
            ));
        }
        Kind::Character => (length, 0),
    };
    Ok(Field {
        name,
        kind,
        length,
        decimals,
    })
}

pub(super) fn dbf(sheet: &Sheet) -> Result<Vec<u8>, String> {
    let (rows, cols) = sheet.extent();
    if cols == 0 || cols > MAX_FIELDS {
        return Err(format!("a .dbf table takes 1 to {MAX_FIELDS} columns"));
    }
    // Each cell's text, made once and reused for measuring and writing.
    let texts: Vec<Option<String>> = sheet
        .cells
        .keys()
        .map(|&position| sheet.text(position))
        .collect();
    let page = CodePage::for_texts(&texts);
    let mut names = std::collections::HashSet::new();
    let mut fields = Vec::new();
    for col in 1..=cols {
        let title = sheet
            .text((1, col))
            .filter(|text| !text.trim().is_empty())
            .unwrap_or_else(|| crate::a1::column_letters(col));
        // Field names hold 10 bytes and must differ.
        let mut name = prefix(&page, &title, 10);
        let mut n = 2;
        while !names.insert(name.to_ascii_uppercase()) {
            let suffix = format!("_{n}");
            name = prefix(&page, &title, 10 - suffix.len());
            name.extend_from_slice(suffix.as_bytes());
            n += 1;
        }
        fields.push(field(sheet, &texts, &page, col, rows, name)?);
    }
    let record_length = 1 + fields.iter().map(|f| f.length).sum::<usize>();
    let header_length = 32 + fields.len() * 32 + 1;
    let records = rows.saturating_sub(1);
    let size = record_length as u64 * u64::from(records);
    if record_length > usize::from(u16::MAX) || size > 1 << 30 {
        return Err("the table is too large to write as .dbf".to_string());
    }
    let mut out = vec![0u8; 32];
    // dBASE III, with a fixed last-update date so output is reproducible.
    out[0] = 0x03;
    out[1..4].copy_from_slice(&[100, 1, 1]);
    out[4..8].copy_from_slice(&records.to_le_bytes());
    out[8..10].copy_from_slice(&(header_length as u16).to_le_bytes());
    out[10..12].copy_from_slice(&(record_length as u16).to_le_bytes());
    out[29] = page.language;
    for field in &fields {
        let mut descriptor = [0u8; 32];
        descriptor[..field.name.len()].copy_from_slice(&field.name);
        descriptor[11] = match field.kind {
            Kind::Character => b'C',
            Kind::Number => b'N',
            Kind::Date => b'D',
            Kind::Logical => b'L',
        };
        descriptor[16] = field.length as u8;
        descriptor[17] = field.decimals as u8;
        out.extend_from_slice(&descriptor);
    }
    out.push(0x0D);
    for row in 2..=rows {
        out.push(b' '); // Not deleted.
        for (col, field) in (1u32..).zip(&fields) {
            let position = (row, col);
            let index = sheet.cells.index_of(&position);
            let cell = index.map(|i| &sheet.cells.0[i].1);
            let text = || index.and_then(|i| texts[i].as_deref()).unwrap_or_default();
            let value = match (field.kind, cell) {
                (_, None) => Vec::new(),
                (Kind::Logical, Some(SheetCell::Bool(b))) => vec![if *b { b'T' } else { b'F' }],
                (Kind::Date, _) => dbf_date(sheet, position).unwrap_or_default().into_bytes(),
                (Kind::Number, Some(_)) => {
                    // Pad to the field's decimals so the column lines up.
                    let mut text = text().to_string();
                    if field.decimals > 0 {
                        let written = text.split_once('.').map_or(0, |(_, f)| f.len());
                        if written == 0 {
                            text.push('.');
                        }
                        text.push_str(&"0".repeat(field.decimals - written));
                    }
                    text.into_bytes()
                }
                _ => page.encode(text()),
            };
            let padding = " ".repeat(field.length.saturating_sub(value.len()));
            // Numbers sit on the right of their field, everything else left.
            if field.kind == Kind::Number {
                out.extend_from_slice(padding.as_bytes());
                out.extend(value);
            } else {
                out.extend(value);
                out.extend_from_slice(padding.as_bytes());
            }
        }
    }
    out.push(0x1A);
    Ok(out)
}
