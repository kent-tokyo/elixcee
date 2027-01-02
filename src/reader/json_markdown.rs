//! JSON, JSON Lines and Markdown tables as workbooks.
//!
//! JSON rows are arrays of values, or objects whose keys become a header row;
//! a top-level object of arrays is one sheet per key. Markdown gives one sheet
//! per table, named after the heading above it. Values keep their JSON types;
//! Markdown text is typed as CSV is.

use super::source::Source;
use super::*;

/// Nesting a document may have.
const MAX_DEPTH: usize = 64;
const MAX_ROW: usize = 1_048_576;
const MAX_COLUMN: usize = 16_384;

enum Json {
    Null,
    Bool(bool),
    Number(f64),
    Text(String),
    Array(Vec<Json>),
    /// In document order.
    Object(Vec<(String, Json)>),
}

struct Parser<'a> {
    text: &'a str,
    at: usize,
    depth: usize,
    /// Values parsed, to bound memory.
    values: usize,
    limit: usize,
}

impl Parser<'_> {
    fn peek(&mut self) -> Option<u8> {
        let bytes = self.text.as_bytes();
        while matches!(bytes.get(self.at), Some(b' ' | b'\t' | b'\n' | b'\r')) {
            self.at += 1;
        }
        bytes.get(self.at).copied()
    }

    fn eat(&mut self, byte: u8) -> bool {
        let found = self.peek() == Some(byte);
        if found {
            self.at += 1;
        }
        found
    }

    fn value(&mut self) -> Option<Json> {
        self.values += 1;
        self.depth += 1;
        if self.depth > MAX_DEPTH || self.values > self.limit {
            return None;
        }
        let value = match self.peek()? {
            b'"' => Json::Text(self.string()?),
            b'[' => {
                self.at += 1;
                let mut items = Vec::new();
                if !self.eat(b']') {
                    loop {
                        items.push(self.value()?);
                        if self.eat(b']') {
                            break;
                        }
                        if !self.eat(b',') {
                            return None;
                        }
                    }
                }
                Json::Array(items)
            }
            b'{' => {
                self.at += 1;
                let mut fields = Vec::new();
                if !self.eat(b'}') {
                    loop {
                        if self.peek()? != b'"' {
                            return None;
                        }
                        let key = self.string()?;
                        if !self.eat(b':') {
                            return None;
                        }
                        fields.push((key, self.value()?));
                        if self.eat(b'}') {
                            break;
                        }
                        if !self.eat(b',') {
                            return None;
                        }
                    }
                }
                Json::Object(fields)
            }
            _ => self.word()?,
        };
        self.depth -= 1;
        Some(value)
    }

    /// `true`, `false`, `null` or a number.
    fn word(&mut self) -> Option<Json> {
        let start = self.at;
        let bytes = self.text.as_bytes();
        while bytes
            .get(self.at)
            .is_some_and(|b| b.is_ascii_alphanumeric() || matches!(b, b'+' | b'-' | b'.'))
        {
            self.at += 1;
        }
        Some(match &self.text[start..self.at] {
            "true" => Json::Bool(true),
            "false" => Json::Bool(false),
            "null" => Json::Null,
            number => {
                let value: f64 = number.parse().ok()?;
                if !value.is_finite() {
                    return None;
                }
                Json::Number(value)
            }
        })
    }

    fn hex4(&mut self) -> Option<u32> {
        let digits = self.text.get(self.at..self.at + 4)?;
        self.at += 4;
        u32::from_str_radix(digits, 16).ok()
    }

    /// The string whose opening quote is next.
    fn string(&mut self) -> Option<String> {
        self.at += 1;
        let mut out = String::new();
        loop {
            let rest = self.text.get(self.at..)?;
            let end = rest.find(['"', '\\'])?;
            out.push_str(&rest[..end]);
            self.at += end + 1;
            if rest.as_bytes()[end] == b'"' {
                return Some(out);
            }
            let escape = *self.text.as_bytes().get(self.at)?;
            self.at += 1;
            out.push(match escape {
                b'"' => '"',
                b'\\' => '\\',
                b'/' => '/',
                b'b' => '\u{8}',
                b'f' => '\u{c}',
                b'n' => '\n',
                b'r' => '\r',
                b't' => '\t',
                b'u' => {
                    let mut code = self.hex4()?;
                    // A surrogate pair is two escapes.
                    if (0xD800..0xDC00).contains(&code) {
                        if self.text.get(self.at..self.at + 2)? != "\\u" {
                            return None;
                        }
                        self.at += 2;
                        let low = self.hex4()?;
                        if !(0xDC00..0xE000).contains(&low) {
                            return None;
                        }
                        code = 0x1_0000 + ((code - 0xD800) << 10) + (low - 0xDC00);
                    }
                    char::from_u32(code)?
                }
                _ => return None,
            });
        }
    }

    /// The whole text as one value.
    fn document(text: &str, limit: usize) -> Option<Json> {
        let mut parser = Parser {
            text,
            at: 0,
            depth: 0,
            values: 0,
            limit,
        };
        let value = parser.value()?;
        parser.peek().is_none().then_some(value)
    }
}

/// Nested arrays and objects stay as their JSON text.
fn write_json(value: &Json, out: &mut String) {
    match value {
        Json::Null => out.push_str("null"),
        Json::Bool(b) => out.push_str(if *b { "true" } else { "false" }),
        Json::Number(n) => out.push_str(&n.to_string()),
        Json::Text(s) => {
            out.push('"');
            for c in s.chars() {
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
        Json::Array(items) => {
            out.push('[');
            for (n, item) in items.iter().enumerate() {
                if n > 0 {
                    out.push(',');
                }
                write_json(item, out);
            }
            out.push(']');
        }
        Json::Object(fields) => {
            out.push('{');
            for (n, (key, item)) in fields.iter().enumerate() {
                if n > 0 {
                    out.push(',');
                }
                write_json(&Json::Text(key.clone()), out);
                out.push(':');
                write_json(item, out);
            }
            out.push('}');
        }
    }
}

fn cell(value: Json) -> Option<SheetCell> {
    match value {
        Json::Null => None,
        Json::Bool(b) => Some(SheetCell::Bool(b)),
        Json::Number(n) => Some(sheet::num_to_cell(n)),
        Json::Text(s) => Some(SheetCell::Str(s.into())),
        nested => {
            let mut text = String::new();
            write_json(&nested, &mut text);
            Some(SheetCell::Str(text.into()))
        }
    }
}

#[derive(Default)]
struct Grid {
    cells: HashMap<(u32, u32), SheetCell>,
}

impl Grid {
    fn put(
        &mut self,
        row: usize,
        col: usize,
        value: Option<SheetCell>,
        budget: &ReadBudget,
    ) -> Result<(), String> {
        let Some(value) = value else {
            return Ok(());
        };
        if row >= MAX_ROW || col >= MAX_COLUMN {
            return Err("the table is larger than a worksheet".to_string());
        }
        if self.cells.len() >= budget.limits.max_sheet_cells {
            return Err(format!(
                "a table has more than {} cells",
                budget.limits.max_sheet_cells
            ));
        }
        self.cells.insert((row as u32 + 1, col as u32 + 1), value);
        Ok(())
    }
}

/// The rows of one sheet. Objects share a header row made of their keys.
fn rows(items: Vec<Json>, budget: &ReadBudget) -> Result<Grid, String> {
    let mut grid = Grid::default();
    let has_header = items.iter().any(|item| matches!(item, Json::Object(_)));
    let mut columns: HashMap<String, usize> = HashMap::new();
    for (n, item) in items.into_iter().enumerate() {
        if n % 4096 == 0 {
            budget.check()?;
        }
        let row = n + usize::from(has_header);
        match item {
            Json::Object(fields) => {
                for (key, value) in fields {
                    let next = columns.len();
                    let col = match columns.get(&key) {
                        Some(&col) => col,
                        None => {
                            grid.put(0, next, Some(SheetCell::Str(key.clone().into())), budget)?;
                            columns.insert(key, next);
                            next
                        }
                    };
                    grid.put(row, col, cell(value), budget)?;
                }
            }
            Json::Array(values) => {
                for (col, value) in values.into_iter().enumerate() {
                    grid.put(row, col, cell(value), budget)?;
                }
            }
            value => grid.put(row, 0, cell(value), budget)?,
        }
    }
    Ok(grid)
}

fn read_utf8(source: &Source<'_>, budget: &mut ReadBudget) -> Result<String, String> {
    let bytes = source.read_all(budget)?;
    foreign::decode_text(&source.to_string(), &bytes, None)
}

/// The most values a JSON document may hold: its cells and their rows.
fn value_limit(budget: &ReadBudget) -> usize {
    budget.limits.max_sheet_cells.saturating_mul(2)
}

fn finish(
    path: &Source<'_>,
    grids: Vec<(Option<String>, Grid)>,
    budget: &ReadBudget,
) -> Result<Vec<WorkbookSheet>, String> {
    validate_workbook_model_count(grids.len())?;
    let single = grids.len() == 1;
    let mut used = Vec::new();
    let mut sheets = Vec::with_capacity(grids.len());
    for (n, (name, grid)) in grids.into_iter().enumerate() {
        let wanted = match name {
            Some(name) if !name.trim().is_empty() => name,
            _ if single => path.sheet_name(),
            _ => format!("Sheet{}", n + 1),
        };
        let name = numbers::sheet_name(&wanted, &mut used);
        validate_sheet_model_within(&name, grid.cells.len(), 0, &budget.limits)?;
        sheets.push(foreign::plain_sheet(
            name,
            grid.cells,
            Vec::new(),
            HashMap::new(),
        ));
    }
    Ok(sheets)
}

pub(super) fn read_json(
    path: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let text = read_utf8(path, &mut budget)?;
    let document = Parser::document(&text, value_limit(&budget))
        .ok_or_else(|| format!("{path}: not valid JSON, or too large"))?;
    let grids = match document {
        Json::Array(items) => vec![(None, rows(items, &budget)?)],
        Json::Object(fields)
            if !fields.is_empty() && fields.iter().all(|(_, v)| matches!(v, Json::Array(_))) =>
        {
            let mut grids = Vec::with_capacity(fields.len());
            for (name, value) in fields {
                if let Json::Array(items) = value {
                    grids.push((Some(name), rows(items, &budget)?));
                }
            }
            grids
        }
        // One record.
        record @ Json::Object(_) => vec![(None, rows(vec![record], &budget)?)],
        _ => return Err(format!("{path}: the JSON holds no rows")),
    };
    finish(path, grids, &budget)
}

pub(super) fn read_json_lines(
    path: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let text = read_utf8(path, &mut budget)?;
    let mut items = Vec::new();
    let mut left = value_limit(&budget);
    for (n, line) in text.lines().enumerate() {
        if line.trim().is_empty() {
            continue;
        }
        let mut parser = Parser {
            text: line,
            at: 0,
            depth: 0,
            values: 0,
            limit: left,
        };
        let value = parser
            .value()
            .filter(|_| parser.peek().is_none())
            .ok_or_else(|| format!("{path}: line {} is not valid JSON, or too large", n + 1))?;
        left -= parser.values;
        items.push(value);
    }
    let grid = rows(items, &budget)?;
    finish(path, vec![(None, grid)], &budget)
}

/// The cells of a table line, outer pipes dropped.
fn table_cells(line: &str) -> Vec<String> {
    let line = line.trim();
    let mut cells = Vec::new();
    let mut cell = String::new();
    let mut chars = line.strip_prefix('|').unwrap_or(line).chars().peekable();
    // Whether the line ended on a pipe, which closes the last cell.
    let mut closed = false;
    while let Some(c) = chars.next() {
        closed = false;
        match c {
            '\\' if matches!(chars.peek(), Some('|' | '\\' | '<' | '&')) => {
                cell.extend(chars.next());
            }
            '|' => {
                cells.push(std::mem::take(&mut cell));
                closed = true;
            }
            '<' => {
                let rest: String = chars.clone().take(4).collect();
                let length = ["br>", "br/>", "br />"]
                    .iter()
                    .find(|tag| {
                        rest.to_ascii_lowercase()
                            .starts_with(&tag[..tag.len().min(4)])
                    })
                    .map(|tag| tag.len());
                match length {
                    Some(length) => {
                        for _ in 0..length {
                            chars.next();
                        }
                        cell.push('\n');
                    }
                    None => cell.push('<'),
                }
            }
            // An encoded space survives the trimming below.
            '&' if chars.clone().take(4).eq("#32;".chars()) => {
                chars.nth(3);
                cell.push('\0');
            }
            c => cell.push(c),
        }
    }
    if !closed {
        cells.push(cell);
    }
    cells.iter().map(|c| c.trim().replace('\0', " ")).collect()
}

/// `| --- | :-: |`, the line under a table's header.
fn is_delimiter_row(line: &str) -> bool {
    line.contains('-')
        && line.contains('|')
        && table_cells(line).iter().all(|cell| {
            !cell.is_empty()
                && cell.contains('-')
                && cell.chars().all(|c| matches!(c, '-' | ':' | ' '))
        })
}

pub(super) fn read_markdown(
    path: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let text = read_utf8(path, &mut budget)?;
    let lines: Vec<&str> = text.lines().collect();
    let mut grids = Vec::new();
    let mut heading: Option<String> = None;
    let mut fence: Option<&str> = None;
    let mut at = 0;
    while at < lines.len() {
        if at % 4096 == 0 {
            budget.check()?;
        }
        let line = lines[at].trim();
        if let Some(open) = fence {
            if line.starts_with(open) {
                fence = None;
            }
            at += 1;
            continue;
        }
        if let Some(open) = ["```", "~~~"].into_iter().find(|f| line.starts_with(f)) {
            fence = Some(open);
            at += 1;
            continue;
        }
        if line.starts_with('#') {
            heading = Some(line.trim_start_matches('#').trim().to_string());
            at += 1;
            continue;
        }
        if !line.contains('|') || !lines.get(at + 1).is_some_and(|l| is_delimiter_row(l)) {
            at += 1;
            continue;
        }
        let mut grid = Grid::default();
        let mut row = 0;
        let mut source = at;
        while source < lines.len() && lines[source].contains('|') {
            if source != at + 1 {
                for (col, value) in table_cells(lines[source]).iter().enumerate() {
                    grid.put(row, col, foreign::typed_text_cell(value), &budget)?;
                }
                row += 1;
            }
            source += 1;
        }
        grids.push((heading.take(), grid));
        validate_workbook_model_count(grids.len())?;
        at = source;
    }
    if grids.is_empty() {
        return Err(format!("{path}: the document holds no table"));
    }
    finish(path, grids, &budget)
}
