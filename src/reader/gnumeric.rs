//! Gnumeric (`.gnumeric`): gzip-compressed XML.
//!
//! Values, formulas, number formats and merged ranges are read. The file
//! keeps no formula results, so a formula cell has no value until the
//! workbook is recalculated.

use std::io::Read;

use super::source::Source;
use super::*;
use std::borrow::Cow;

const MAX_ROW: u32 = 1_048_576;
const MAX_COLUMN: u32 = 16_384;
/// Past this many formatted regions, formats are left out.
const MAX_REGIONS: usize = 4_096;

/// An area of one number format, 0-based and inclusive.
struct Region {
    rows: (u32, u32),
    cols: (u32, u32),
    format: String,
}

#[derive(Default)]
struct Sheet {
    name: String,
    cells: HashMap<(u32, u32), SheetCell>,
    formulas: HashMap<(u32, u32), String>,
    merges: Vec<MergeRect>,
    regions: Vec<Region>,
    /// Shared formulas by id: where each was written and its text.
    shared: HashMap<String, ((u32, u32), String)>,
}

/// `formula` as filled from `from` to `to`: relative references move.
fn shift(formula: &str, from: (u32, u32), to: (u32, u32)) -> Option<String> {
    let rows = i64::from(to.0) - i64::from(from.0);
    let cols = i64::from(to.1) - i64::from(from.1);
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len());
    let mut at = 0;
    while at < chars.len() {
        let c = chars[at];
        // Text and quoted sheet names are copied as they are.
        if c == '"' || c == '\'' {
            out.push(c);
            at += 1;
            while at < chars.len() {
                out.push(chars[at]);
                at += 1;
                if chars[at - 1] == c {
                    break;
                }
            }
            continue;
        }
        if !(c == '$' || c.is_alphanumeric() || c == '_') {
            out.push(c);
            at += 1;
            continue;
        }
        let start = at;
        while chars
            .get(at)
            .is_some_and(|&c| c == '$' || c == '_' || c == '.' || c.is_alphanumeric())
        {
            at += 1;
        }
        let word: String = chars[start..at].iter().collect();
        // `LOG10(` is a function and `AB1!` a sheet.
        let reference = !matches!(chars.get(at), Some('(' | '!'));
        match reference.then(|| moved(&word, rows, cols)).flatten() {
            Some(moved) => out.push_str(&moved?),
            None => out.push_str(&word),
        }
    }
    Some(out)
}

/// `None` if `word` is not a cell reference; `Some(None)` if moving it
/// leaves the sheet.
fn moved(word: &str, rows: i64, cols: i64) -> Option<Option<String>> {
    let (col_fixed, rest) = match word.strip_prefix('$') {
        Some(rest) => (true, rest),
        None => (false, word),
    };
    let letters: String = rest.chars().take_while(char::is_ascii_alphabetic).collect();
    let rest = &rest[letters.len()..];
    let (row_fixed, digits) = match rest.strip_prefix('$') {
        Some(digits) => (true, digits),
        None => (false, rest),
    };
    if letters.is_empty()
        || letters.len() > 3
        || digits.is_empty()
        || !digits.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let column = letters.bytes().fold(0i64, |n, b| {
        n * 26 + i64::from(b.to_ascii_uppercase() - b'A' + 1)
    });
    let row: i64 = digits.parse().ok()?;
    if column > i64::from(MAX_COLUMN) || row < 1 || row > i64::from(MAX_ROW) {
        return None;
    }
    let column = column + if col_fixed { 0 } else { cols };
    let row = row + if row_fixed { 0 } else { rows };
    if !(1..=i64::from(MAX_COLUMN)).contains(&column) || !(1..=i64::from(MAX_ROW)).contains(&row) {
        return Some(None);
    }
    let dollar = |fixed| if fixed { "$" } else { "" };
    Some(Some(format!(
        "{}{}{}{row}",
        dollar(col_fixed),
        column_letters(column as u32),
        dollar(row_fixed),
    )))
}

fn number(attrs: &[xml::Attr<'_>], name: &str) -> Option<u32> {
    attr_get(attrs, name)?.parse().ok()
}

/// A `<gnm:Cell>` with its content.
struct Cell {
    at: (u32, u32),
    kind: Option<u32>,
    shared: Option<String>,
    text: String,
}

fn store(sheet: &mut Sheet, cell: Cell) {
    let at = (cell.at.0 + 1, cell.at.1 + 1);
    let value = match cell.kind {
        // Booleans, numbers, errors and strings are marked with their type;
        // an unmarked cell is an expression.
        Some(20) => SheetCell::Bool(cell.text.eq_ignore_ascii_case("true")),
        Some(30 | 40) => match cell.text.trim().parse::<f64>() {
            Ok(value) if value.is_finite() => sheet::num_to_cell(value),
            _ => return,
        },
        Some(50) => SheetCell::Error(cell.text.parse().unwrap_or(ExcelError::Value)),
        Some(60) => SheetCell::Str(cell.text.into()),
        Some(_) => return,
        None => {
            let formula = if let Some(body) = cell.text.strip_prefix('=') {
                if let Some(id) = cell.shared {
                    sheet.shared.insert(id, (at, body.to_string()));
                }
                Some(body.to_string())
            } else if let Some((from, body)) =
                cell.shared.as_ref().and_then(|id| sheet.shared.get(id))
            {
                shift(body, *from, at)
            } else {
                if !cell.text.is_empty() {
                    sheet.cells.insert(at, SheetCell::Str(cell.text.into()));
                }
                None
            };
            if let Some(formula) = formula {
                sheet.formulas.insert(at, formula);
            }
            return;
        }
    };
    sheet.cells.insert(at, value);
}

fn parse(path: &str, text: &str, budget: &ReadBudget) -> Result<Vec<Sheet>, String> {
    let mut iter = XmlIter::new(text);
    let mut sheets: Vec<Sheet> = Vec::new();
    let mut workbook = false;
    // The element whose text is being collected.
    let mut in_name = false;
    let mut merge: Option<String> = None;
    let mut cell: Option<Cell> = None;
    let mut region: Option<Region> = None;
    let mut cells = 0usize;
    let mut events = 0usize;
    while let Some(event) = iter.next_ev() {
        events += 1;
        if events.is_multiple_of(4096) {
            budget.check()?;
        }
        match &event {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                let closed = matches!(event, Ev::SelfClose(..));
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "Workbook" => workbook = true,
                    "Sheet" => {
                        sheets.push(Sheet::default());
                        validate_workbook_model_count(sheets.len())?;
                    }
                    "Name" if !closed => {
                        in_name = sheets.last().is_some_and(|s| s.name.is_empty());
                    }
                    "Merge" if !closed => merge = Some(String::new()),
                    "StyleRegion" => {
                        let at = |name| number(attrs, name);
                        region = match (at("startRow"), at("endRow"), at("startCol"), at("endCol"))
                        {
                            (Some(r1), Some(r2), Some(c1), Some(c2)) => Some(Region {
                                rows: (r1, r2),
                                cols: (c1, c2),
                                format: String::new(),
                            }),
                            _ => None,
                        };
                    }
                    "Style" => {
                        if let Some(mut region) = region.take()
                            && let Some(format) = attr_get(attrs, "Format")
                            && !format.eq_ignore_ascii_case("General")
                            && let Some(sheet) = sheets.last_mut()
                            && sheet.regions.len() < MAX_REGIONS
                        {
                            region.format = xml_unescape_cow(format).into_owned();
                            sheet.regions.push(region);
                        }
                    }
                    "Cell" => {
                        let (Some(row), Some(col)) = (number(attrs, "Row"), number(attrs, "Col"))
                        else {
                            continue;
                        };
                        if row >= MAX_ROW || col >= MAX_COLUMN {
                            return Err(format!("{path}: a cell is outside the sheet"));
                        }
                        cells += 1;
                        if cells > budget.limits.max_sheet_cells {
                            return Err(format!(
                                "{path}: more than {} cells",
                                budget.limits.max_sheet_cells
                            ));
                        }
                        let found = Cell {
                            at: (row, col),
                            kind: number(attrs, "ValueType"),
                            shared: attr_get(attrs, "ExprID").map(str::to_string),
                            text: String::new(),
                        };
                        match sheets.last_mut() {
                            Some(sheet) if closed => store(sheet, found),
                            Some(_) => cell = Some(found),
                            None => {}
                        }
                    }
                    _ => {}
                }
            }
            Ev::Text(value) => {
                let value = || xml_unescape_cow(value);
                if let Some(cell) = &mut cell {
                    cell.text.push_str(&value());
                } else if let Some(merge) = &mut merge {
                    merge.push_str(&value());
                } else if in_name && let Some(sheet) = sheets.last_mut() {
                    sheet.name.push_str(&value());
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "Name" => in_name = false,
                    "Cell" => {
                        if let (Some(cell), Some(sheet)) = (cell.take(), sheets.last_mut()) {
                            store(sheet, cell);
                        }
                    }
                    "Merge" => {
                        if let (Some(range), Some(sheet)) = (merge.take(), sheets.last_mut())
                            && let Some((first, last)) = range.trim().split_once(':')
                            && let (Some(first), Some(last)) =
                                (parse_cell_ref(first), parse_cell_ref(last))
                        {
                            sheet.merges.push((first, last));
                        }
                    }
                    _ => {}
                }
            }
        }
    }
    if !workbook || sheets.is_empty() {
        return Err(format!("{path} is not a Gnumeric workbook"));
    }
    Ok(sheets)
}

/// `B3` as a 1-based `(row, column)`.
fn parse_cell_ref(text: &str) -> Option<(u32, u32)> {
    let letters: String = text.chars().take_while(char::is_ascii_alphabetic).collect();
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let column = letters.bytes().fold(0u32, |n, b| {
        n * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)
    });
    let row: u32 = text[letters.len()..].parse().ok()?;
    ((1..=MAX_ROW).contains(&row) && column <= MAX_COLUMN).then_some((row, column))
}

pub(super) fn read_gnumeric(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let path = &source.to_string();
    let mut bytes = source.read_all(&mut budget)?;
    if bytes.starts_with(&[0x1F, 0x8B]) {
        let limit = budget.limits.max_zip_entry_bytes;
        let mut plain = Vec::new();
        flate2::read::GzDecoder::new(&bytes[..])
            .take(limit.saturating_add(1))
            .read_to_end(&mut plain)
            .map_err(|e| format!("{path}: {e}"))?;
        if plain.len() as u64 > limit {
            return Err(format!("{path}: the workbook is too large when unpacked"));
        }
        budget.charge(plain.len() as u64, "Gnumeric")?;
        bytes = Cow::Owned(plain);
    }
    let text = foreign::decode_text(path, &bytes, None)?;
    let mut sheets = Vec::new();
    for (n, mut sheet) in parse(path, &text, &budget)?.into_iter().enumerate() {
        if sheet.name.is_empty() {
            sheet.name = format!("Sheet{}", n + 1);
        }
        let mut formats = HashMap::new();
        for &(row, col) in sheet.cells.keys().chain(sheet.formulas.keys()) {
            if let Some(region) = sheet.regions.iter().find(|r| {
                (r.rows.0..=r.rows.1).contains(&(row - 1))
                    && (r.cols.0..=r.cols.1).contains(&(col - 1))
            }) {
                formats.insert((row, col), region.format.clone());
            }
        }
        validate_sheet_model_within(
            &sheet.name,
            sheet.cells.len(),
            sheet.merges.len(),
            &budget.limits,
        )?;
        let mut found = foreign::plain_sheet(sheet.name, sheet.cells, sheet.merges, formats);
        found.formulas = sheet.formulas;
        sheets.push(found);
    }
    Ok(sheets)
}
