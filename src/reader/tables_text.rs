//! dBASE (`.dbf`), SYLK (`.slk`) and Data Interchange Format (`.dif`)
//! tables, each read as one sheet.

use std::collections::HashMap;

use super::foreign::{decode_text, plain_sheet};
use super::source::Source;
use super::{ReadBudget, ReadOptions, SheetCell, WorkbookSheet, num_to_cell};

const MAX_ROW: u32 = 1_048_576;
const MAX_COL: u32 = 16_384;

/// Cells collected from one table, bounded by `max_sheet_cells`.
struct Grid {
    cells: HashMap<(u32, u32), SheetCell>,
    formats: HashMap<(u32, u32), String>,
    formulas: HashMap<(u32, u32), String>,
    max_cells: usize,
}

impl Grid {
    fn new(budget: &ReadBudget) -> Self {
        Self {
            cells: HashMap::new(),
            formats: HashMap::new(),
            formulas: HashMap::new(),
            max_cells: budget.limits.max_sheet_cells,
        }
    }

    fn set(&mut self, row: u32, col: u32, cell: SheetCell) -> Result<(), String> {
        if row == 0 || col == 0 || row > MAX_ROW || col > MAX_COL {
            return Err(format!(
                "the table has a cell outside Excel's limits (row {row}, column {col})"
            ));
        }
        self.cells.insert((row, col), cell);
        if self.cells.len() > self.max_cells {
            return Err(format!(
                "sheet has too many cells (more than {})",
                self.max_cells
            ));
        }
        Ok(())
    }

    fn into_sheets(self, source: &Source<'_>) -> Vec<WorkbookSheet> {
        let mut sheet = plain_sheet(source.sheet_name(), self.cells, Vec::new(), self.formats);
        sheet.formulas = self.formulas;
        vec![sheet]
    }
}

fn finite(text: &str) -> Option<f64> {
    text.trim().parse::<f64>().ok().filter(|v| v.is_finite())
}

// ── dBASE ────────────────────────────────────────────────────────────────────

struct Field {
    name: String,
    kind: u8,
    offset: usize,
    length: usize,
}

/// The code page named by a `.dbf` header's language-driver byte.
fn dbf_encoding(language: u8) -> Option<&'static str> {
    Some(match language {
        0x13 | 0x7B => "shift_jis",
        0x4D | 0x7A => "gbk",
        0x4E | 0x79 => "euc-kr",
        0x4F | 0x78 => "big5",
        0x01 | 0x02 | 0x03 | 0x57 | 0x58 | 0x59 => "windows-1252",
        0xC8 => "windows-1250",
        0xC9 => "windows-1251",
        0xCA => "windows-1254",
        0xCB => "windows-1253",
        _ => return None,
    })
}

pub(super) fn read_dbf(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let path = &source.to_string();
    let bytes = source.read_all(&mut budget)?;
    let invalid = || format!("{path} is not a dBASE (.dbf) table");
    let header = bytes.get(..32).ok_or_else(invalid)?;
    let version = header[0];
    // dBASE III/IV/5, FoxPro and Visual FoxPro.
    if !matches!(
        version,
        0x02 | 0x03
            | 0x04
            | 0x05
            | 0x30
            | 0x31
            | 0x32
            | 0x43
            | 0x63
            | 0x83
            | 0x8B
            | 0x8E
            | 0xCB
            | 0xF5
            | 0xFB
    ) {
        return Err(invalid());
    }
    let header_len = usize::from(u16::from_le_bytes([header[8], header[9]]));
    let record_len = usize::from(u16::from_le_bytes([header[10], header[11]]));
    let encoding = dbf_encoding(header[29]);
    if header_len < 33 || record_len < 1 || header_len > bytes.len() {
        return Err(invalid());
    }
    let mut fields = Vec::new();
    let mut offset = 1; // The deletion flag.
    for descriptor in bytes[32..header_len].as_chunks::<32>().0 {
        if descriptor[0] == 0x0D {
            break;
        }
        let name_end = descriptor[..11].iter().position(|&b| b == 0).unwrap_or(11);
        let length = usize::from(descriptor[16]);
        fields.push(Field {
            name: decode_text(path, &descriptor[..name_end], encoding)?,
            kind: descriptor[11].to_ascii_uppercase(),
            offset,
            length,
        });
        offset += length;
    }
    if fields.is_empty() || offset > record_len {
        return Err(invalid());
    }

    let mut grid = Grid::new(&budget);
    for (col, field) in (1u32..).zip(&fields) {
        grid.set(1, col, SheetCell::Str(field.name.clone().into()))?;
    }
    // The record count in the header is not trusted over the file's length.
    let declared = u32::from_le_bytes([header[4], header[5], header[6], header[7]]) as usize;
    let mut row = 1u32;
    for (index, record) in bytes[header_len..]
        .chunks_exact(record_len)
        .take(declared)
        .enumerate()
    {
        if index.is_multiple_of(4096) {
            budget.check()?;
        }
        if record[0] == b'*' {
            continue; // Deleted.
        }
        row += 1;
        for (col, field) in (1u32..).zip(&fields) {
            let raw = &record[field.offset..field.offset + field.length];
            let Some((cell, format)) = dbf_value(path, field.kind, version, raw, encoding)? else {
                continue;
            };
            grid.set(row, col, cell)?;
            if let Some(format) = format {
                grid.formats.insert((row, col), format.to_string());
            }
        }
    }
    Ok(grid.into_sheets(source))
}

type DbfValue = Option<(SheetCell, Option<&'static str>)>;

fn dbf_value(
    path: &str,
    kind: u8,
    version: u8,
    raw: &[u8],
    encoding: Option<&str>,
) -> Result<DbfValue, String> {
    let ascii = || String::from_utf8_lossy(raw).trim().to_string();
    // Visual FoxPro keeps these as binary numbers.
    let foxpro = matches!(version, 0x30..=0x32);
    Ok(match kind {
        b'N' | b'F' => finite(&ascii()).map(|v| (num_to_cell(v), None)),
        b'L' => match raw.first() {
            Some(b'T' | b't' | b'Y' | b'y') => Some((SheetCell::Bool(true), None)),
            Some(b'F' | b'f' | b'N' | b'n') => Some((SheetCell::Bool(false), None)),
            _ => None,
        },
        b'D' => {
            let text = ascii();
            (text.len() == 8 && text.bytes().all(|b| b.is_ascii_digit()))
                .then(|| {
                    super::ods_date_serial(&format!(
                        "{}-{}-{}",
                        &text[..4],
                        &text[4..6],
                        &text[6..]
                    ))
                })
                .flatten()
                .map(|serial| (num_to_cell(serial), Some("yyyy-mm-dd")))
        }
        b'I' if foxpro && raw.len() == 4 => Some((
            SheetCell::Integer(i64::from(i32::from_le_bytes(
                raw.try_into().unwrap_or_default(),
            ))),
            None,
        )),
        b'B' if foxpro && raw.len() == 8 => {
            let value = f64::from_le_bytes(raw.try_into().unwrap_or_default());
            value.is_finite().then(|| (num_to_cell(value), None))
        }
        b'Y' if foxpro && raw.len() == 8 => {
            let value = i64::from_le_bytes(raw.try_into().unwrap_or_default()) as f64 / 10_000.0;
            Some((num_to_cell(value), None))
        }
        b'T' if foxpro && raw.len() == 8 => {
            // Julian day number, then milliseconds since midnight.
            let day = i32::from_le_bytes(raw[..4].try_into().unwrap_or_default());
            let millis = u32::from_le_bytes(raw[4..].try_into().unwrap_or_default());
            let serial = f64::from(day) - 2_415_019.0 + f64::from(millis) / 86_400_000.0;
            (day > 0 && serial >= 61.0).then(|| (num_to_cell(serial), Some("yyyy-mm-dd hh:mm:ss")))
        }
        // Memo, binary and OLE fields point into a side file.
        b'M' | b'G' | b'P' => None,
        _ => {
            let text = decode_text(path, raw, encoding)?;
            let text = text.trim_end_matches([' ', '\0']);
            (!text.is_empty()).then(|| (SheetCell::Str(text.to_string().into()), None))
        }
    })
}

// ── SYLK ─────────────────────────────────────────────────────────────────────

/// Split a record on `;`, where `;;` stands for a literal semicolon.
fn sylk_fields(line: &str) -> Vec<String> {
    let mut fields = vec![String::new()];
    let mut chars = line.chars().peekable();
    while let Some(c) = chars.next() {
        if c == ';' {
            if chars.peek() == Some(&';') {
                chars.next();
            } else {
                fields.push(String::new());
                continue;
            }
        }
        if let Some(field) = fields.last_mut() {
            field.push(c);
        }
    }
    fields
}

fn sylk_value(text: &str) -> Option<SheetCell> {
    if let Some(inner) = text.strip_prefix('"') {
        let inner = inner.strip_suffix('"').unwrap_or(inner);
        return (!inner.is_empty()).then(|| SheetCell::Str(inner.replace("\"\"", "\"").into()));
    }
    match text {
        "TRUE" => Some(SheetCell::Bool(true)),
        "FALSE" => Some(SheetCell::Bool(false)),
        _ if text.starts_with('#') => text
            .parse::<crate::types::ExcelError>()
            .ok()
            .map(SheetCell::Error),
        _ => finite(text).map(num_to_cell),
    }
}

/// One `R`/`C` coordinate: `[n]` is relative to `base`, `n` is absolute and
/// nothing means `base` itself. Returns the coordinate, whether it is
/// absolute, and the length read.
fn r1c1_part(chars: &[char], base: u32) -> Option<(i64, bool, usize)> {
    let digits = |from: usize| {
        chars[from..]
            .iter()
            .take_while(|c| c.is_ascii_digit())
            .count()
    };
    if chars.first() == Some(&'[') {
        let sign = usize::from(chars.get(1) == Some(&'-'));
        let len = digits(1 + sign);
        let end = 1 + sign + len;
        if len == 0 || chars.get(end) != Some(&']') {
            return None;
        }
        let text: String = chars[1..end].iter().collect();
        let offset: i64 = text.parse().ok()?;
        return Some((i64::from(base).checked_add(offset)?, false, end + 1));
    }
    let len = digits(0);
    if len == 0 {
        return Some((i64::from(base), false, 0));
    }
    let text: String = chars[..len].iter().collect();
    Some((text.parse().ok()?, true, len))
}

/// An R1C1 formula at `(row, col)` in A1 notation. `None` for whole-row and
/// whole-column references or coordinates off the sheet; the cell then keeps
/// its cached value only.
fn r1c1_to_a1(formula: &str, row: u32, col: u32) -> Option<String> {
    let chars: Vec<char> = formula.chars().collect();
    let word = |c: char| c.is_alphanumeric() || c == '_' || c == '.';
    let mut out = String::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' || c == '\'' {
            // A string or a quoted sheet name, copied through.
            let end = i + 1 + chars[i + 1..].iter().position(|&x| x == c)?;
            out.extend(&chars[i..=end]);
            i = end + 1;
            continue;
        }
        let starts_word = i == 0 || !word(chars[i - 1]);
        if starts_word && matches!(c, 'R' | 'C') {
            if c == 'R'
                && let Some((r, row_abs, used)) = r1c1_part(&chars[i + 1..], row)
                && chars.get(i + 1 + used) == Some(&'C')
                && let Some((k, col_abs, used_col)) = r1c1_part(&chars[i + 2 + used..], col)
                && chars
                    .get(i + 2 + used + used_col)
                    .is_none_or(|&x| !word(x) && x != '(' && x != '!')
            {
                if !(1..=i64::from(MAX_ROW)).contains(&r) || !(1..=i64::from(MAX_COL)).contains(&k)
                {
                    return None;
                }
                if col_abs {
                    out.push('$');
                }
                out.push_str(&crate::a1::column_letters(k as u32));
                if row_abs {
                    out.push('$');
                }
                out.push_str(&r.to_string());
                i += 2 + used + used_col;
                continue;
            }
            // A bare `R…`/`C…` reference (a whole row or column).
            if let Some((_, _, used)) = r1c1_part(&chars[i + 1..], 0)
                && chars
                    .get(i + 1 + used)
                    .is_none_or(|&x| !word(x) && x != '(' && x != '!')
            {
                return None;
            }
        }
        out.push(c);
        i += 1;
    }
    Some(out)
}

pub(super) fn read_slk(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let path = &source.to_string();
    let bytes = source.read_all(&mut budget)?;
    let text = decode_text(path, &bytes, Some("windows-1252"))?;
    if !text.starts_with("ID;") {
        return Err(format!("{path} is not a SYLK (.slk) file"));
    }
    // LibreOffice writes `E` formulas in A1 notation, Excel in R1C1.
    let a1_formulas = text
        .lines()
        .next()
        .is_some_and(|line| line.contains("PCALC"));
    let mut grid = Grid::new(&budget);
    // `P;P` records define the number formats that `F;P<n>` refers to.
    let mut pictures: Vec<String> = Vec::new();
    let mut styled: HashMap<(u32, u32), usize> = HashMap::new();
    let (mut row, mut col) = (1u32, 1u32);
    for (index, line) in text.lines().enumerate() {
        if index.is_multiple_of(4096) {
            budget.check()?;
        }
        let fields = sylk_fields(line);
        match fields.first().map(String::as_str) {
            Some("P") => {
                if let Some(picture) = fields.get(1).and_then(|f| f.strip_prefix('P')) {
                    pictures.push(picture.replace('\\', ""));
                }
            }
            Some(kind @ ("C" | "F")) => {
                let (mut value, mut formula, mut picture) = (None, None, None);
                for field in &fields[1..] {
                    let Some(tag) = field.chars().next() else {
                        continue;
                    };
                    let rest = &field[tag.len_utf8()..];
                    match tag {
                        'X' => col = rest.parse().map_err(|_| format!("{path}: bad column"))?,
                        'Y' => row = rest.parse().map_err(|_| format!("{path}: bad row"))?,
                        'K' if kind == "C" => value = Some(rest),
                        'E' if kind == "C" => formula = Some(rest),
                        'P' if kind == "F" => picture = rest.parse::<usize>().ok(),
                        _ => {}
                    }
                }
                if let Some(picture) = picture {
                    styled.insert((row, col), picture);
                    if styled.len() > grid.max_cells {
                        return Err(format!("{path}: too many formatted cells"));
                    }
                }
                if let Some(cell) = value.and_then(sylk_value) {
                    grid.set(row, col, cell)?;
                }
                let formula = formula.and_then(|f| {
                    if a1_formulas {
                        Some(f.to_string())
                    } else {
                        r1c1_to_a1(f, row, col)
                    }
                });
                if let Some(formula) = formula {
                    grid.formulas.insert((row, col), formula);
                    if grid.formulas.len() > grid.max_cells {
                        return Err(format!("{path}: too many formulas"));
                    }
                }
            }
            Some("E") => break,
            _ => {}
        }
    }
    for (position, picture) in styled {
        if let Some(code) = pictures.get(picture)
            && !code.eq_ignore_ascii_case("general")
            && matches!(
                grid.cells.get(&position),
                Some(SheetCell::Integer(_) | SheetCell::Float(_))
            )
        {
            grid.formats.insert(position, code.clone());
        }
    }
    Ok(grid.into_sheets(source))
}

// ── DIF ──────────────────────────────────────────────────────────────────────

pub(super) fn read_dif(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let path = &source.to_string();
    let bytes = source.read_all(&mut budget)?;
    let text = decode_text(path, &bytes, Some("windows-1252"))?;
    let invalid = || format!("{path} is not a Data Interchange Format (.dif) file");
    let mut lines = text.lines();
    if lines.next().map(str::trim) != Some("TABLE") {
        return Err(invalid());
    }
    // Header items are three lines each, up to `DATA` and its two.
    loop {
        if lines.next().ok_or_else(invalid)?.trim() == "DATA" {
            lines.next();
            lines.next();
            break;
        }
    }
    let mut grid = Grid::new(&budget);
    let (mut row, mut col) = (0u32, 0u32);
    let mut records = 0usize;
    while let (Some(head), Some(second)) = (lines.next(), lines.next()) {
        records += 1;
        if records.is_multiple_of(4096) {
            budget.check()?;
        }
        let (kind, number) = head.split_once(',').ok_or_else(invalid)?;
        let second = second.trim_end();
        let cell = match kind.trim() {
            "-1" => match second.trim() {
                "BOT" => {
                    row = row.saturating_add(1);
                    col = 0;
                    continue;
                }
                "EOD" => break,
                _ => return Err(invalid()),
            },
            "0" => match second.trim() {
                // Some writers put ISO dates where a number belongs.
                "V" => match finite(number) {
                    Some(value) => Some(num_to_cell(value)),
                    None => super::ods_date_serial(number.trim()).map(|serial| {
                        let at = (row, col.saturating_add(1));
                        grid.formats.insert(at, "yyyy-mm-dd".to_string());
                        num_to_cell(serial)
                    }),
                },
                "TRUE" => Some(SheetCell::Bool(true)),
                "FALSE" => Some(SheetCell::Bool(false)),
                "NA" => Some(SheetCell::Error(crate::types::ExcelError::NA)),
                "ERROR" => Some(SheetCell::Error(crate::types::ExcelError::Value)),
                _ => None,
            },
            "1" => {
                let value = second
                    .strip_prefix('"')
                    .map(|v| v.strip_suffix('"').unwrap_or(v).replace("\"\"", "\""))
                    .unwrap_or_else(|| second.to_string());
                (!value.is_empty()).then(|| SheetCell::Str(value.into()))
            }
            _ => return Err(invalid()),
        };
        col = col.saturating_add(1);
        if let Some(cell) = cell {
            grid.set(row, col, cell)?;
        }
    }
    Ok(grid.into_sheets(source))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn write(name: &str, bytes: &[u8]) -> String {
        let path = std::env::temp_dir().join(format!("elixcee-{}-{name}", std::process::id()));
        std::fs::write(&path, bytes).unwrap();
        path.to_str().unwrap().to_string()
    }

    fn dbf() -> Vec<u8> {
        let fields: [(&str, u8, u8); 4] = [
            ("NAME", b'C', 6),
            ("QTY", b'N', 4),
            ("OK", b'L', 1),
            ("DAY", b'D', 8),
        ];
        let header_len = 32 + fields.len() * 32 + 1;
        let record_len: usize = 1 + fields.iter().map(|f| usize::from(f.2)).sum::<usize>();
        let mut out = vec![0u8; 32];
        out[0] = 0x03;
        out[4] = 3;
        out[8..10].copy_from_slice(&(header_len as u16).to_le_bytes());
        out[10..12].copy_from_slice(&(record_len as u16).to_le_bytes());
        out[29] = 0x7B;
        for (name, kind, length) in fields {
            let mut descriptor = [0u8; 32];
            descriptor[..name.len()].copy_from_slice(name.as_bytes());
            descriptor[11] = kind;
            descriptor[16] = length;
            out.extend_from_slice(&descriptor);
        }
        out.push(0x0D);
        out.extend_from_slice(b" apple   12T20260102");
        out.extend_from_slice(b"*gone     1F20260102");
        out.extend_from_slice(b" pear  -1.5?        ");
        out.truncate(header_len + record_len * 3);
        out.push(0x1A);
        out
    }

    #[test]
    fn dbf_fields_and_deleted_records() {
        let path = write("t.dbf", &dbf());
        let sheet = &read_dbf(&Source::path(&path), &ReadOptions::default()).unwrap()[0];
        assert_eq!(sheet.cells[&(1, 4)], SheetCell::Str("DAY".into()));
        assert_eq!(sheet.cells[&(2, 1)], SheetCell::Str("apple".into()));
        assert_eq!(sheet.cells[&(2, 2)], SheetCell::Integer(12));
        assert_eq!(sheet.cells[&(2, 3)], SheetCell::Bool(true));
        assert_eq!(sheet.cells[&(2, 4)], SheetCell::Integer(46024));
        assert_eq!(sheet.cells[&(3, 2)], SheetCell::Float(-1.5));
        assert!(!sheet.cells.contains_key(&(3, 3)));
        assert_eq!(sheet.cell_number_formats[&(2, 4)], "yyyy-mm-dd");
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn slk_values_formulas_and_formats() {
        let path = write(
            "t.slk",
            b"ID;PWXL;N;E\nP;PGeneral\nP;Pyyyy\\-mm\\-dd\nF;P1;X3;Y1\nC;X1;Y1;K2\nC;X2;K\"a;;b\"\nC;X3;K46024\nC;X1;Y2;K4;ERC*2\nC;X2;K4;ER[-1]C[-1]+R1C1\nC;X3;K0;ESUM(C1)\nE\n",
        );
        let sheet = &read_slk(&Source::path(&path), &ReadOptions::default()).unwrap()[0];
        assert_eq!(sheet.cells[&(1, 1)], SheetCell::Integer(2));
        assert_eq!(sheet.cells[&(1, 2)], SheetCell::Str("a;b".into()));
        assert_eq!(sheet.cell_number_formats[&(1, 3)], "yyyy-mm-dd");
        assert_eq!(sheet.formulas[&(2, 2)], "A1+$A$1");
        assert!(!sheet.formulas.contains_key(&(2, 3)));
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn r1c1_formulas() {
        assert_eq!(r1c1_to_a1("R[1]C+1", 2, 2).as_deref(), Some("B3+1"));
        assert_eq!(
            r1c1_to_a1("SUM(R1C:R[-1]C)", 5, 1).as_deref(),
            Some("SUM(A$1:A4)")
        );
        assert_eq!(
            r1c1_to_a1("IF(RC[1],\"RC\",ROUND(1,0))", 1, 1).as_deref(),
            Some("IF(B1,\"RC\",ROUND(1,0))")
        );
        assert_eq!(r1c1_to_a1("R[-5]C", 1, 1), None);
        assert_eq!(r1c1_to_a1("SUM(C2)", 1, 1), None);
    }

    #[test]
    fn dif_rows_and_types() {
        let path = write(
            "t.dif",
            b"TABLE\r\n0,1\r\n\"x\"\r\nDATA\r\n0,0\r\n\"\"\r\n-1,0\r\nBOT\r\n1,0\r\n\"a\"\r\n0,2.5\r\nV\r\n-1,0\r\nBOT\r\n0,1\r\nTRUE\r\n0,0\r\nNA\r\n-1,0\r\nEOD\r\n",
        );
        let sheet = &read_dif(&Source::path(&path), &ReadOptions::default()).unwrap()[0];
        assert_eq!(sheet.cells[&(1, 1)], SheetCell::Str("a".into()));
        assert_eq!(sheet.cells[&(1, 2)], SheetCell::Float(2.5));
        assert_eq!(sheet.cells[&(2, 1)], SheetCell::Bool(true));
        assert_eq!(
            sheet.cells[&(2, 2)],
            SheetCell::Error(crate::types::ExcelError::NA)
        );
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn damaged_tables_are_errors_not_panics() {
        let options = ReadOptions::default();
        let mut bytes = dbf();
        for cut in [0, 10, 33, 100, bytes.len() - 3] {
            let path = write("cut.dbf", &bytes[..cut]);
            let _ = read_dbf(&Source::path(&path), &options);
            std::fs::remove_file(path).unwrap();
        }
        for at in 0..bytes.len() {
            let old = bytes[at];
            bytes[at] = 0xFF;
            let path = write("flip.dbf", &bytes);
            let _ = read_dbf(&Source::path(&path), &options);
            std::fs::remove_file(path).unwrap();
            bytes[at] = old;
        }
        for text in ["", "ID;\nC;X99999999;Y1;K1\n", "ID;\nC;X;K\nC;K\"\n"] {
            let path = write("bad.slk", text.as_bytes());
            let _ = read_slk(&Source::path(&path), &options);
            std::fs::remove_file(path).unwrap();
        }
        for text in ["TABLE\n", "TABLE\nDATA\n0,0\n\"\"\n0,1\nV\n", "x"] {
            let path = write("bad.dif", text.as_bytes());
            assert!(read_dif(&Source::path(&path), &options).is_err());
            std::fs::remove_file(path).unwrap();
        }
    }
}
