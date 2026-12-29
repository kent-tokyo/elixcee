//! Values-only output: CSV/TSV, an HTML table and XML Spreadsheet 2003.
//!
//! CSV, TSV and HTML hold one sheet, the active one, as Excel saves them;
//! SpreadsheetML holds every sheet. Cells keep their cached values; formulas
//! are not written.

use std::collections::HashMap;

use super::*;
use crate::reader::SheetCell;

mod tables;

/// The largest rectangle (rows × columns) a text output spells out.
const MAX_GRID: u64 = 50_000_000;

#[derive(Clone, Copy)]
pub(super) enum TextFormat {
    Delimited(char),
    Html,
    SpreadsheetMl,
    Json,
    JsonLines,
    Markdown,
    Dbf,
    Slk,
    Dif,
}

impl TextFormat {
    pub(super) fn for_path(path: &str) -> Option<Self> {
        let extension = std::path::Path::new(path)
            .extension()?
            .to_str()?
            .to_ascii_lowercase();
        Some(match extension.as_str() {
            "csv" | "txt" => Self::Delimited(','),
            "tsv" | "tab" => Self::Delimited('\t'),
            "html" | "htm" => Self::Html,
            "xml" => Self::SpreadsheetMl,
            "json" => Self::Json,
            "jsonl" | "ndjson" => Self::JsonLines,
            "md" | "markdown" => Self::Markdown,
            "dbf" => Self::Dbf,
            "slk" => Self::Slk,
            "dif" => Self::Dif,
            _ => return None,
        })
    }
}

pub(super) fn save_text_impl(vm: &Vm, path: &str, format: TextFormat) -> Result<(), String> {
    let text = match format {
        TextFormat::Delimited(delimiter) => {
            let sheet = Sheet::collect(vm, &vm.active_sheet)?;
            crate::delimited::render_sheet(
                sheet.extent(),
                |position| sheet.cells.get(&position),
                &sheet.formats,
                delimiter,
                '.',
            )
        }
        TextFormat::Html => html(vm, &Sheet::collect(vm, &vm.active_sheet)?),
        TextFormat::SpreadsheetMl => spreadsheetml(vm)?,
        TextFormat::Json => json(vm)?,
        TextFormat::JsonLines => json_lines(&Sheet::collect(vm, &vm.active_sheet)?),
        TextFormat::Markdown => markdown(vm)?,
        TextFormat::Slk => tables::slk(&Sheet::collect(vm, &vm.active_sheet)?),
        TextFormat::Dif => tables::dif(&Sheet::collect(vm, &vm.active_sheet)?),
        TextFormat::Dbf => {
            let data = tables::dbf(&Sheet::collect(vm, &vm.active_sheet)?)?;
            return replace_output(path, &data);
        }
    };
    replace_output(path, text.as_bytes())
}

/// A sheet's cells in row then column order, the order they are collected in.
#[derive(Default)]
struct Cells(Vec<((u32, u32), SheetCell)>);

impl Cells {
    fn index_of(&self, position: &(u32, u32)) -> Option<usize> {
        self.0.binary_search_by_key(position, |&(p, _)| p).ok()
    }

    fn get(&self, position: &(u32, u32)) -> Option<&SheetCell> {
        Some(&self.0[self.index_of(position)?].1)
    }

    fn keys(&self) -> impl Iterator<Item = &(u32, u32)> {
        self.0.iter().map(|(position, _)| position)
    }

    fn iter(&self) -> impl Iterator<Item = (&(u32, u32), &SheetCell)> {
        self.0.iter().map(|(position, cell)| (position, cell))
    }
}

struct Sheet {
    cells: Cells,
    formats: HashMap<(u32, u32), String>,
}

impl Sheet {
    fn collect(vm: &Vm, key: &str) -> Result<Self, String> {
        let date1904 = vm.workbook_date1904();
        let source = vm.get_sheet_cells(key);
        let number_formats = vm.xl.cell_number_formats.get(key);
        let mut cells = Vec::with_capacity(source.map_or(0, |c| c.len()));
        let mut formats = HashMap::new();
        let (mut rows, mut cols) = (0u32, 0u32);
        for (&(row, col), content) in source.into_iter().flat_map(|c| c.iter()) {
            let mut code = number_formats
                .and_then(|formats| formats.get(&(row, col)))
                .map(String::as_str);
            let cell = match &content.value {
                Variant::Integer(n) => SheetCell::Integer(*n),
                Variant::Float(f) => SheetCell::Float(*f),
                Variant::Str(s) => SheetCell::Str(s.clone()),
                Variant::Boolean(b) => SheetCell::Bool(*b),
                Variant::Error(e) => SheetCell::Error(e.clone()),
                Variant::Date(serial) => {
                    code = code.or(Some("yyyy-mm-dd"));
                    SheetCell::Integer(*serial)
                }
                _ => continue,
            };
            // Dates are written from 1900-system serials.
            let cell = match (code, cell) {
                (Some(code), SheetCell::Integer(n))
                    if date1904 && crate::formula::is_date_format(code) =>
                {
                    SheetCell::Integer(n.saturating_add(1462))
                }
                (Some(code), SheetCell::Float(f))
                    if date1904 && crate::formula::is_date_format(code) =>
                {
                    SheetCell::Float(f + 1462.0)
                }
                (_, cell) => cell,
            };
            if let Some(code) = code {
                formats.insert((row, col), code.to_string());
            }
            cells.push(((row, col), cell));
            rows = rows.max(row);
            cols = cols.max(col);
        }
        if u64::from(rows) * u64::from(cols) > MAX_GRID {
            return Err(format!(
                "sheet is too large to write as text ({rows} rows by {cols} columns)"
            ));
        }
        Ok(Self {
            cells: Cells(cells),
            formats,
        })
    }

    fn date(&self, position: (u32, u32)) -> Option<String> {
        let code = self.formats.get(&position)?;
        if !crate::formula::is_date_format(code) {
            return None;
        }
        match self.cells.get(&position)? {
            SheetCell::Integer(n) => iso_date_time(*n as f64, false),
            SheetCell::Float(f) => iso_date_time(*f, false),
            _ => None,
        }
    }
}

fn number_text(cell: &SheetCell) -> Option<String> {
    match cell {
        SheetCell::Integer(n) => Some(n.to_string()),
        SheetCell::Float(f) if f.is_finite() => Some(f.to_string()),
        _ => None,
    }
}

fn html(vm: &Vm, sheet: &Sheet) -> String {
    let merges = vm.xl.merged_ranges.get(&vm.active_sheet);
    let merges: &[_] = merges.map_or(&[], Vec::as_slice);
    let mut anchors = HashMap::new();
    let mut covered = std::collections::HashSet::new();
    let (mut rows, mut cols) = (0, 0);
    for position in sheet.cells.keys() {
        rows = rows.max(position.0);
        cols = cols.max(position.1);
    }
    for &((top, left), (bottom, right)) in merges {
        let area = u64::from(bottom - top + 1) * u64::from(right - left + 1);
        if area > 1_000_000 {
            continue;
        }
        anchors.insert((top, left), (bottom - top + 1, right - left + 1));
        for row in top..=bottom {
            for col in left..=right {
                if (row, col) != (top, left) {
                    covered.insert((row, col));
                }
            }
        }
        rows = rows.max(bottom);
        cols = cols.max(right);
    }
    let name = attribute_escape(&vm.sheet_display_name(&vm.active_sheet));
    let mut out = format!(
        "<!DOCTYPE html>\n<html xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n<head>\n\
         <meta charset=\"utf-8\">\n<title>{name}</title>\n</head>\n<body>\n<table>\n"
    );
    for row in 1..=rows {
        out.push_str("<tr>");
        for col in 1..=cols {
            if covered.contains(&(row, col)) {
                continue;
            }
            out.push_str("<td");
            if let Some((r, c)) = anchors.get(&(row, col)) {
                out.push_str(&format!(" rowspan=\"{r}\" colspan=\"{c}\""));
            }
            let cell = sheet.cells.get(&(row, col));
            let text = match cell {
                Some(SheetCell::Str(s)) => {
                    out.push_str(" style=\"white-space:pre; mso-number-format:'\\@'\"");
                    Some(s.to_string())
                }
                Some(SheetCell::Bool(b)) => Some(if *b { "TRUE" } else { "FALSE" }.to_string()),
                Some(SheetCell::Error(e)) => Some(e.as_str().to_string()),
                Some(number) => {
                    let value = number_text(number);
                    match (sheet.date((row, col)), value) {
                        (Some(date), Some(value)) => {
                            out.push_str(&format!(" x:num=\"{value}\""));
                            Some(date.replace('T', " "))
                        }
                        (_, value) => value,
                    }
                }
                None => None,
            };
            out.push('>');
            if let Some(text) = text {
                for (index, line) in text.split('\n').enumerate() {
                    if index > 0 {
                        out.push_str("<br>");
                    }
                    out.push_str(&attribute_escape(line));
                }
            }
            out.push_str("</td>");
        }
        out.push_str("</tr>\n");
    }
    out.push_str("</table>\n</body>\n</html>\n");
    out
}

impl Sheet {
    /// The last row and column that hold a cell.
    fn extent(&self) -> (u32, u32) {
        self.cells
            .keys()
            .fold((0, 0), |(rows, cols), &(r, c)| (rows.max(r), cols.max(c)))
    }

    /// A cell as plain text, a date in ISO form.
    fn text(&self, position: (u32, u32)) -> Option<String> {
        Some(match self.cells.get(&position)? {
            SheetCell::Str(s) => s.to_string(),
            SheetCell::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            SheetCell::Error(e) => e.as_str().to_string(),
            number => self
                .date(position)
                .map(|date| date.replace('T', " "))
                .or_else(|| number_text(number))?,
        })
    }

    fn json_value(&self, position: (u32, u32), out: &mut String) {
        match self.cells.get(&position) {
            None => out.push_str("null"),
            Some(SheetCell::Bool(b)) => out.push_str(if *b { "true" } else { "false" }),
            Some(cell @ (SheetCell::Integer(_) | SheetCell::Float(_))) => {
                match (self.date(position), number_text(cell)) {
                    (Some(date), _) => json_string(&date, out),
                    (None, Some(number)) => out.push_str(&number),
                    (None, None) => out.push_str("null"),
                }
            }
            Some(_) => match self.text(position) {
                Some(text) => json_string(&text, out),
                None => out.push_str("null"),
            },
        }
    }
}

fn json_string(text: &str, out: &mut String) {
    out.push('"');
    for c in text.chars() {
        match c {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if c < ' ' => out.push_str(&format!("\\u{:04x}", u32::from(c))),
            c => out.push(c),
        }
    }
    out.push('"');
}

/// Every sheet, each as an array of rows.
fn json(vm: &Vm) -> Result<String, String> {
    let mut out = String::from("{");
    for (n, key) in vm.xl.sheet_order.iter().enumerate() {
        let sheet = Sheet::collect(vm, key)?;
        out.push_str(if n == 0 { "\n" } else { ",\n" });
        json_string(&vm.sheet_display_name(key), &mut out);
        out.push_str(": [");
        let (rows, cols) = sheet.extent();
        for row in 1..=rows {
            out.push_str(if row == 1 { "\n  [" } else { ",\n  [" });
            for col in 1..=cols {
                if col > 1 {
                    out.push(',');
                }
                sheet.json_value((row, col), &mut out);
            }
            out.push(']');
        }
        out.push_str(if rows == 0 { "]" } else { "\n]" });
    }
    out.push_str("\n}\n");
    Ok(out)
}

/// One object per row under the first one, keyed by the first row. A blank
/// or repeated heading is replaced, so no value is lost.
fn json_lines(sheet: &Sheet) -> String {
    let (rows, cols) = sheet.extent();
    let mut keys: Vec<String> = Vec::new();
    let mut used = std::collections::HashSet::new();
    for col in 1..=cols {
        let base = sheet
            .text((1, col))
            .filter(|text| !text.is_empty())
            .unwrap_or_else(|| crate::a1::column_letters(col));
        let mut key = base.clone();
        let mut n = 2;
        while !used.insert(key.clone()) {
            key = format!("{base}_{n}");
            n += 1;
        }
        keys.push(key);
    }
    let mut out = String::new();
    for row in 2..=rows {
        out.push('{');
        for (col, key) in (1..=cols).zip(&keys) {
            if col > 1 {
                out.push(',');
            }
            json_string(key, &mut out);
            out.push(':');
            sheet.json_value((row, col), &mut out);
        }
        out.push_str("}\n");
    }
    out
}

/// Every sheet as a table under its name, the first row as the header.
fn markdown(vm: &Vm) -> Result<String, String> {
    let mut out = String::new();
    for key in &vm.xl.sheet_order {
        let sheet = Sheet::collect(vm, key)?;
        if !out.is_empty() {
            out.push('\n');
        }
        out.push_str(&format!("## {}\n\n", vm.sheet_display_name(key)));
        let (rows, cols) = sheet.extent();
        for row in 1..=rows {
            out.push('|');
            for col in 1..=cols {
                let text = sheet.text((row, col)).unwrap_or_default();
                let start = text.len() - text.trim_start_matches(' ').len();
                let end = text.trim_end_matches(' ').len().max(start);
                let (lead, tail) = ("&#32;".repeat(start), "&#32;".repeat(text.len() - end));
                let text = text[start..end]
                    .replace('\\', "\\\\")
                    .replace("&#32;", "\\&#32;")
                    .replace('|', "\\|")
                    .replace("<br", "\\<br")
                    .replace("\r\n", "<br>")
                    .replace(['\r', '\n'], "<br>");
                out.push_str(&format!(" {lead}{text}{tail} |"));
            }
            out.push('\n');
            if row == 1 {
                out.push('|');
                out.push_str(&" --- |".repeat(cols as usize));
                out.push('\n');
            }
        }
    }
    Ok(out)
}

fn spreadsheetml(vm: &Vm) -> Result<String, String> {
    let mut styles: Vec<String> = Vec::new();
    let mut body = String::new();
    for key in &vm.xl.sheet_order {
        let sheet = Sheet::collect(vm, key)?;
        let name = attribute_escape(&vm.sheet_display_name(key));
        body.push_str(&format!("<Worksheet ss:Name=\"{name}\">\n<Table>\n"));
        let mut anchors = HashMap::new();
        let mut positions: std::collections::BTreeSet<(u32, u32)> =
            sheet.cells.keys().copied().collect();
        for &((top, left), (bottom, right)) in
            vm.xl.merged_ranges.get(key).map_or(&[][..], Vec::as_slice)
        {
            anchors.insert((top, left), (bottom - top, right - left));
            positions.insert((top, left));
        }
        let mut current = 0;
        for (row, col) in positions {
            if row != current {
                if current != 0 {
                    body.push_str("</Row>\n");
                }
                body.push_str(&format!("<Row ss:Index=\"{row}\">"));
                current = row;
            }
            body.push_str(&format!("<Cell ss:Index=\"{col}\""));
            if let Some((down, across)) = anchors.get(&(row, col)) {
                if *across > 0 {
                    body.push_str(&format!(" ss:MergeAcross=\"{across}\""));
                }
                if *down > 0 {
                    body.push_str(&format!(" ss:MergeDown=\"{down}\""));
                }
            }
            if let Some(code) = sheet.formats.get(&(row, col))
                && !code.eq_ignore_ascii_case("general")
            {
                let index = styles.iter().position(|s| s == code).unwrap_or_else(|| {
                    styles.push(code.clone());
                    styles.len() - 1
                });
                body.push_str(&format!(" ss:StyleID=\"s{index}\""));
            }
            let data = sheet.cells.get(&(row, col)).and_then(|cell| {
                match (sheet.date((row, col)), cell) {
                    (Some(date), _) => {
                        let date = if date.contains('T') {
                            format!("{date}.000")
                        } else {
                            format!("{date}T00:00:00.000")
                        };
                        Some(("DateTime", date))
                    }
                    (None, SheetCell::Str(s)) => Some(("String", s.to_string())),
                    (None, SheetCell::Bool(b)) => Some(("Boolean", u8::from(*b).to_string())),
                    (None, SheetCell::Error(e)) => Some(("Error", e.as_str().to_string())),
                    (None, number) => number_text(number).map(|n| ("Number", n)),
                }
            });
            match data {
                Some((kind, value)) => body.push_str(&format!(
                    "><Data ss:Type=\"{kind}\">{}</Data></Cell>",
                    attribute_escape(&value)
                )),
                None => body.push_str("/>"),
            }
        }
        if current != 0 {
            body.push_str("</Row>\n");
        }
        body.push_str("</Table>\n</Worksheet>\n");
    }
    let mut out = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<?mso-application progid=\"Excel.Sheet\"?>\n\
         <Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\" \
         xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">\n<Styles>\n",
    );
    for (index, code) in styles.iter().enumerate() {
        out.push_str(&format!(
            "<Style ss:ID=\"s{index}\"><NumberFormat ss:Format=\"{}\"/></Style>\n",
            attribute_escape(code)
        ));
    }
    out.push_str("</Styles>\n");
    out.push_str(&body);
    out.push_str("</Workbook>\n");
    Ok(out)
}
