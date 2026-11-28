//! Values-only worksheet reader behind `elixcee.read_values`.
//!
//! `load_workbook` builds an editable workbook: styles, formulas, merges,
//! tables and everything else a later save needs, stored in per-cell hash
//! maps. A caller that only wants the cell values pays for all of that. This
//! module reads one worksheet's values straight into a flat, row-major cell
//! list, skipping styles and every optional worksheet feature.
//!
//! The values it returns are exactly the values `load_workbook(path)` followed
//! by `get_range("A1:<last cell>")` would return. To keep that true without a
//! second copy of every parsing rule, the byte scanner below only accepts the
//! plain shapes that real writers emit (`<c r=".." t=".."><v>..</v></c>`,
//! inline strings with a single `<t>`, formulas with a cached value). On
//! anything else (namespace prefixes, rich inline text, CDATA, comments,
//! a missing cell reference, an out-of-range shared-string index, ...) it
//! gives up and the worksheet is parsed again by the full reader
//! (`xlsx_sheet_cells_validated`), so unusual input gets the full reader's
//! values and the full reader's errors.

use super::{
    ExcelError, ReadBudget, ReadOptions, SHEET_MAX_CELLS, SheetCell, XML_MAX_ATTRIBUTE_VALUE_BYTES,
    XML_MAX_ATTRIBUTES, XML_MAX_ELEMENTS, XML_MAX_TEXT_NODE_BYTES, XmlBudgetValidator, XmlIter,
    num_to_cell, parse_cell_ref, resolve_xlsx_target, validate_shared_strings,
    validate_sheet_model, validate_workbook_model_count, validate_workbook_sheet_elements,
    validate_workbook_sheets, validate_xml_preamble, validate_zip_archive_with_budget,
    xlsx_parse_cell, xlsx_shared_strings, xlsx_sheet_cells_validated, xlsx_workbook_sheets,
    xlsx_worksheet_rels, xml_unescape_cow, zip_read_text_unvalidated_with_budget,
    zip_read_text_with_budget,
};
use std::borrow::Cow;
use std::collections::HashMap;
use zip::ZipArchive;

/// Largest dense grid `read_values` will build (rows × columns of the used
/// range, empty cells included). A single far-away cell such as XFD1048576
/// would otherwise ask for billions of `None`s.
pub(crate) const VALUES_GRID_MAX_CELLS: u64 = 50_000_000;

/// One non-empty cell value. Text is kept as a byte range into the worksheet
/// XML whenever it needed no entity decoding, so plain strings are never
/// copied before they become Python strings.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum FastCell {
    Int(i64),
    Float(f64),
    /// Index into `SheetValues::shared`.
    Shared(u32),
    /// `SheetValues::xml[start..end]`.
    Slice {
        start: u32,
        end: u32,
    },
    /// Index into `SheetValues::owned`.
    Owned(u32),
    Bool(bool),
    Error(ExcelError),
}

/// The values of one worksheet, sorted by `(row, col)` with no duplicates.
pub(crate) struct SheetValues {
    xml: String,
    pub(crate) shared: Vec<String>,
    owned: Vec<String>,
    /// `(row, col, value)`, 1-based, sorted, unique.
    pub(crate) cells: Vec<(u32, u32, FastCell)>,
    /// Last used row / column (0 for an empty sheet). The grid starts at A1.
    pub(crate) rows: u32,
    pub(crate) cols: u32,
    /// Whether the byte scanner handled the sheet (false: the full reader did).
    #[cfg_attr(not(test), allow(dead_code))]
    pub(crate) fast: bool,
}

impl SheetValues {
    /// The text of a `Slice` or `Owned` cell (`""` for other variants).
    pub(crate) fn text(&self, cell: &FastCell) -> &str {
        match cell {
            FastCell::Slice { start, end } => &self.xml[*start as usize..*end as usize],
            FastCell::Owned(index) => &self.owned[*index as usize],
            FastCell::Shared(index) => &self.shared[*index as usize],
            _ => "",
        }
    }

    fn from_sheet_cells(
        cells: HashMap<(u32, u32), SheetCell>,
        shared: Vec<String>,
        fast: bool,
    ) -> Self {
        let mut owned = Vec::new();
        let mut list: Vec<(u32, u32, FastCell)> = cells
            .into_iter()
            .map(|((row, col), cell)| {
                let value = match cell {
                    SheetCell::Integer(n) => FastCell::Int(n),
                    SheetCell::Float(f) => FastCell::Float(f),
                    SheetCell::Bool(b) => FastCell::Bool(b),
                    SheetCell::Error(e) => FastCell::Error(e),
                    SheetCell::Str(s) => {
                        owned.push(s);
                        FastCell::Owned((owned.len() - 1) as u32)
                    }
                };
                (row, col, value)
            })
            .collect();
        list.sort_unstable_by_key(|(row, col, _)| (*row, *col));
        let mut values = SheetValues {
            xml: String::new(),
            shared,
            owned,
            cells: list,
            rows: 0,
            cols: 0,
            fast,
        };
        values.compute_extent();
        values
    }

    fn compute_extent(&mut self) {
        self.rows = self.cells.last().map_or(0, |(row, _, _)| *row);
        self.cols = self.cells.iter().map(|(_, col, _)| *col).max().unwrap_or(0);
    }

    fn check_grid_size(&self) -> Result<(), String> {
        let total = u64::from(self.rows) * u64::from(self.cols);
        if total > VALUES_GRID_MAX_CELLS {
            return Err(format!(
                "used range is too large for read_values: {} rows x {} columns \
                 (maximum is {} cells); use load_workbook(...).get_range or open_stream",
                self.rows, self.cols, VALUES_GRID_MAX_CELLS
            ));
        }
        Ok(())
    }
}

/// Read the values of one worksheet (`sheet` matched case-insensitively,
/// default the first sheet) from an `.xlsx`/`.xlsm`/`.ods` file.
pub(crate) fn read_sheet_values(
    path: &str,
    sheet: Option<&str>,
    options: &ReadOptions,
) -> Result<SheetValues, String> {
    let mut budget = ReadBudget::new(options)?;
    budget.check()?;
    let extension = std::path::Path::new(path)
        .extension()
        .and_then(|value| value.to_str());
    if extension.is_some_and(|value| value.eq_ignore_ascii_case("ods")) {
        let sheets = super::read_workbook_with_options(path, options)?;
        let chosen = choose_sheet(sheets.iter().map(|s| s.name.as_str()), sheet)?;
        let mut sheets = sheets;
        let ws = sheets.swap_remove(chosen);
        let values = SheetValues::from_sheet_cells(ws.cells, Vec::new(), false);
        values.check_grid_size()?;
        return Ok(values);
    }
    if !extension.is_some_and(|value| {
        value.eq_ignore_ascii_case("xlsx") || value.eq_ignore_ascii_case("xlsm")
    }) {
        return Err("unsupported input extension; use .xlsx, .xlsm, or .ods".to_string());
    }
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    validate_zip_archive_with_budget(&mut archive, &mut budget)?;
    budget.check()?;
    let wb_xml = zip_read_text_with_budget(&mut archive, "xl/workbook.xml", &budget)?;
    validate_workbook_sheet_elements(&wb_xml)?;
    let sheet_refs = xlsx_workbook_sheets(&wb_xml);
    validate_workbook_sheets(&sheet_refs)?;
    validate_workbook_model_count(sheet_refs.len())?;
    let rels_xml = zip_read_text_with_budget(&mut archive, "xl/_rels/workbook.xml.rels", &budget)?;
    let rels = xlsx_worksheet_rels(&rels_xml)?;
    let chosen = choose_sheet(sheet_refs.iter().map(|(name, ..)| name.as_str()), sheet)?;
    let (name, rid, _, _) = &sheet_refs[chosen];
    let target = rels
        .get(rid)
        .ok_or_else(|| format!("worksheet relationship is missing for {name} ({rid})"))?;
    let zip_path = resolve_xlsx_target(target)?;
    if archive.index_for_name(&zip_path).is_none() {
        return Err(format!("worksheet part is missing: {zip_path}"));
    }

    let shared: Vec<String> = if archive.index_for_name("xl/sharedStrings.xml").is_some() {
        let xml = zip_read_text_with_budget(&mut archive, "xl/sharedStrings.xml", &budget)?;
        budget.check()?;
        let strings = xlsx_shared_strings(&xml);
        validate_shared_strings(&strings)?;
        strings
    } else {
        Vec::new()
    };

    let xml = zip_read_text_unvalidated_with_budget(&mut archive, &zip_path, &budget)?;
    budget.check()?;
    let values = match scan_worksheet(&zip_path, &xml, shared.len(), &budget)? {
        Some(scan) => {
            let mut values = SheetValues {
                xml,
                shared,
                owned: scan.owned,
                cells: scan.cells,
                rows: 0,
                cols: 0,
                fast: true,
            };
            if !scan.sorted {
                normalise_order(&mut values.cells);
            }
            values.compute_extent();
            values
        }
        None => {
            let data = xlsx_sheet_cells_validated(&zip_path, &xml, &shared, &[], &budget)?;
            SheetValues::from_sheet_cells(data.cells, shared, false)
        }
    };
    validate_sheet_model(name, values.cells.len(), 0)?;
    values.check_grid_size()?;
    Ok(values)
}

fn choose_sheet<'a>(
    mut names: impl Iterator<Item = &'a str>,
    wanted: Option<&str>,
) -> Result<usize, String> {
    match wanted {
        None => names
            .next()
            .map(|_| 0)
            .ok_or_else(|| "Workbook has no sheets".to_string()),
        Some(wanted) => {
            let wanted_lower = wanted.to_lowercase();
            names
                .position(|name| name.to_lowercase() == wanted_lower)
                .ok_or_else(|| format!("sheet not found: {wanted}"))
        }
    }
}

/// Sort by `(row, col)` keeping the LAST value written for a repeated cell,
/// matching the full reader's `HashMap::insert` overwrite.
fn normalise_order(cells: &mut Vec<(u32, u32, FastCell)>) {
    // Stable sort keeps document order among duplicates.
    cells.sort_by_key(|(row, col, _)| (*row, *col));
    let mut out: Vec<(u32, u32, FastCell)> = Vec::with_capacity(cells.len());
    for cell in cells.drain(..) {
        if let Some(last) = out.last_mut()
            && last.0 == cell.0
            && last.1 == cell.1
        {
            *last = cell;
        } else {
            out.push(cell);
        }
    }
    *cells = out;
}

struct Scan {
    cells: Vec<(u32, u32, FastCell)>,
    owned: Vec<String>,
    sorted: bool,
}

/// Validate the parts of the worksheet outside `<sheetData>` with the full
/// XML validator and scan `<sheetData>` itself with the byte scanner.
/// `Ok(None)` means "not a shape the scanner handles; use the full reader".
fn scan_worksheet(
    name: &str,
    xml: &str,
    shared_len: usize,
    budget: &ReadBudget,
) -> Result<Option<Scan>, String> {
    // Control characters and DTD/entity declarations are rejected anywhere in
    // the document, cell text included, exactly as the full reader does.
    check_preamble(name, xml)?;
    let Some(open) = xml.find("<sheetData") else {
        return Ok(None);
    };
    let after_name = open + "<sheetData".len();
    let Some(&delim) = xml.as_bytes().get(after_name) else {
        return Ok(None);
    };
    if !matches!(delim, b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n') {
        return Ok(None);
    }
    let mut scanner = Scanner::new(xml, after_name, shared_len, budget);
    let Some((self_close, attrs)) = scanner.tag_attrs() else {
        return Ok(None);
    };
    scanner.attributes += attrs;
    let body_end = if self_close {
        scanner.pos
    } else {
        match scanner.sheet_data()? {
            Some(end) => end,
            None => return Ok(None),
        }
    };
    let prefix = &xml[..open];
    let suffix = &xml[body_end..];
    // A second sheetData, or cell markup outside it, is something the full
    // reader would still pick up; leave such files to it.
    if suffix.contains("sheetData") || prefix.contains("sheetData") {
        return Ok(None);
    }
    let mut outer = String::with_capacity(prefix.len() + suffix.len() + 12);
    outer.push_str(prefix);
    outer.push_str("<sheetData/>");
    outer.push_str(suffix);
    let mut validator = XmlBudgetValidator::new(name, &outer)?;
    let mut iter = XmlIter::new(&outer);
    while let Some(event) = iter.next_ev() {
        validator.observe(&event)?;
    }
    let outer_elements = validator.elements;
    let outer_attributes = validator.attributes;
    validator.finish(iter.malformed)?;
    if scanner.elements.saturating_add(outer_elements) > XML_MAX_ELEMENTS
        || scanner.attributes.saturating_add(outer_attributes) > XML_MAX_ATTRIBUTES
        || scanner.cells.len() > SHEET_MAX_CELLS
    {
        // Over a structural limit: let the full reader produce its error.
        return Ok(None);
    }
    Ok(Some(Scan {
        cells: scanner.cells,
        owned: scanner.owned,
        sorted: scanner.sorted,
    }))
}

/// `validate_xml_preamble` on a whole worksheet, without decoding every
/// character: a branch-free pass over 64-byte blocks flags any block holding
/// a byte that could start a forbidden control character (C0 other than tab,
/// LF and CR; DEL; the `0xC2` lead byte of C1 controls) or a `!` (for
/// `<!DOCTYPE`/`<!ENTITY`). Only if some block is flagged does the exact
/// check run, so its verdict and error text are unchanged.
fn check_preamble(name: &str, xml: &str) -> Result<(), String> {
    fn suspicious(b: u8) -> bool {
        (b < 0x20 && b != b'\t' && b != b'\n' && b != b'\r')
            | (b == 0x7F)
            | (b == 0xC2)
            | (b == b'!')
    }
    let bytes = xml.as_bytes();
    let mut blocks = bytes.chunks_exact(64);
    let mut flagged = false;
    for block in &mut blocks {
        if block.iter().fold(false, |acc, &b| acc | suspicious(b)) {
            flagged = true;
            break;
        }
    }
    if !flagged {
        flagged = blocks.remainder().iter().any(|&b| suspicious(b));
    }
    if flagged {
        validate_xml_preamble(name, xml)
    } else {
        Ok(())
    }
}

struct Scanner<'a> {
    s: &'a str,
    b: &'a [u8],
    pos: usize,
    shared_len: usize,
    budget: &'a ReadBudget,
    event_checks: bool,
    cells: Vec<(u32, u32, FastCell)>,
    owned: Vec<String>,
    sorted: bool,
    last: (u32, u32),
    elements: usize,
    attributes: usize,
}

/// The attributes of a `<c>` (or `<v>`/`<t>`) start tag this reader cares
/// about. `None` inside means absent.
#[derive(Default)]
struct CellAttrs<'a> {
    r: Option<&'a str>,
    t: Option<&'a str>,
    space: Option<&'a str>,
}

fn is_ws(b: u8) -> bool {
    matches!(b, b' ' | b'\t' | b'\r' | b'\n')
}

impl<'a> Scanner<'a> {
    fn new(s: &'a str, pos: usize, shared_len: usize, budget: &'a ReadBudget) -> Self {
        Scanner {
            s,
            b: s.as_bytes(),
            pos,
            shared_len,
            budget,
            event_checks: budget.needs_event_checks(),
            cells: Vec::with_capacity(s.len() / 32),
            owned: Vec::new(),
            sorted: true,
            last: (0, 0),
            elements: 1,
            attributes: 0,
        }
    }

    fn skip_ws(&mut self) {
        while self.pos < self.b.len() && is_ws(self.b[self.pos]) {
            self.pos += 1;
        }
    }

    /// Skip whitespace; `None` when anything else precedes the next tag.
    fn skip_to_tag(&mut self) -> Option<()> {
        self.skip_ws();
        (self.b.get(self.pos) == Some(&b'<')).then_some(())
    }

    /// At `pos` right after `<name`: does the name end here?
    fn name_ends(&self) -> bool {
        self.b
            .get(self.pos)
            .is_some_and(|&b| b == b'>' || b == b'/' || is_ws(b))
    }

    /// Try to consume `lit` at `pos`.
    fn eat(&mut self, lit: &[u8]) -> bool {
        if self.b[self.pos..].starts_with(lit) {
            self.pos += lit.len();
            true
        } else {
            false
        }
    }

    /// Consume `</name` + optional whitespace + `>`.
    fn close_tag(&mut self, name: &[u8]) -> Option<()> {
        if !self.eat(b"</") || !self.eat(name) {
            return None;
        }
        self.skip_ws();
        self.eat(b">").then_some(())
    }

    /// Parse the attributes of a start tag whose name was just consumed,
    /// through its closing `>` or `/>`. Returns `(self_closing, attribute
    /// count)`. Rejects (`None`) anything the strict attribute parser and
    /// the XML budget validator would reject.
    fn tag_attrs(&mut self) -> Option<(bool, usize)> {
        self.cell_attrs()
            .map(|(self_close, _, count)| (self_close, count))
    }

    /// One `name="value"`; returns borrowed (name, value).
    fn attr(&mut self) -> Option<(&'a str, &'a str)> {
        let start = self.pos;
        while let Some(&b) = self.b.get(self.pos) {
            if b == b'=' || is_ws(b) || matches!(b, b'<' | b'>' | b'/' | b'"' | b'\'') {
                break;
            }
            self.pos += 1;
        }
        if self.pos == start {
            return None;
        }
        let name = &self.s[start..self.pos];
        self.skip_ws();
        if !self.eat(b"=") {
            return None;
        }
        self.skip_ws();
        let quote = *self.b.get(self.pos)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        self.pos += 1;
        let value_start = self.pos;
        let len = self.b[value_start..].iter().position(|&b| b == quote)?;
        let value = &self.s[value_start..value_start + len];
        if value.contains('<') || value.len() > XML_MAX_ATTRIBUTE_VALUE_BYTES {
            return None;
        }
        self.pos = value_start + len + 1;
        Some((name, value))
    }

    /// Like `tag_attrs`, but captures `r`, `t` and `xml:space`. Any
    /// ambiguity in those (a prefixed alias, a repeat, an entity) gives up.
    fn cell_attrs(&mut self) -> Option<(bool, CellAttrs<'a>, usize)> {
        let mut attrs = CellAttrs::default();
        let mut names: [&str; 8] = [""; 8];
        let mut count = 0;
        loop {
            self.skip_ws();
            match self.b.get(self.pos)? {
                b'>' => {
                    self.pos += 1;
                    return Some((false, attrs, count));
                }
                b'/' => {
                    self.pos += 1;
                    return self.eat(b">").then_some((true, attrs, count));
                }
                _ => {
                    let (name, value) = self.attr()?;
                    if count == names.len() || names[..count].contains(&name) {
                        return None;
                    }
                    names[count] = name;
                    count += 1;
                    let slot = match name {
                        "r" => &mut attrs.r,
                        "t" => &mut attrs.t,
                        "xml:space" => &mut attrs.space,
                        _ => {
                            // `attr_get` also matches a prefixed name by its
                            // local part; don't guess which one it would pick.
                            let local = name.rsplit(':').next().unwrap_or(name);
                            if matches!(local, "r" | "t" | "space") {
                                return None;
                            }
                            continue;
                        }
                    };
                    if slot.is_some() || value.contains('&') {
                        return None;
                    }
                    *slot = Some(value);
                }
            }
        }
    }

    /// Text up to the next `<`, as a byte range.
    fn text(&mut self) -> Option<(usize, usize)> {
        let start = self.pos;
        let len = self.s[start..].find('<')?;
        self.pos = start + len;
        if len > XML_MAX_TEXT_NODE_BYTES {
            return None;
        }
        Some((start, start + len))
    }

    /// Scan the body of `<sheetData>`. Returns the byte offset just past
    /// `</sheetData>`, or `None` to fall back to the full reader.
    fn sheet_data(&mut self) -> Result<Option<usize>, String> {
        let mut in_row = false;
        loop {
            if self.skip_to_tag().is_none() {
                return Ok(None);
            }
            self.pos += 1;
            match self.b.get(self.pos) {
                Some(b'c') => {
                    self.pos += 1;
                    if !in_row || !self.name_ends() {
                        return Ok(None);
                    }
                    if self.cell().is_none() {
                        return Ok(None);
                    }
                    if self.event_checks && self.cells.len().is_multiple_of(4096) {
                        self.budget.check()?;
                    }
                }
                Some(b'r') => {
                    if !self.eat(b"row") || in_row || !self.name_ends() {
                        return Ok(None);
                    }
                    let Some((self_close, attrs)) = self.tag_attrs() else {
                        return Ok(None);
                    };
                    self.elements += 1;
                    self.attributes += attrs;
                    in_row = !self_close;
                }
                Some(b'/') => {
                    self.pos -= 1;
                    if in_row {
                        if self.close_tag(b"row").is_none() {
                            return Ok(None);
                        }
                        in_row = false;
                    } else {
                        if self.close_tag(b"sheetData").is_none() {
                            return Ok(None);
                        }
                        return Ok(Some(self.pos));
                    }
                }
                _ => return Ok(None),
            }
        }
    }

    /// One `<c ...>...</c>`, the `<c` already consumed.
    fn cell(&mut self) -> Option<()> {
        let (self_close, attrs, count) = self.cell_attrs()?;
        self.elements += 1;
        self.attributes += count;
        let (row, col) = parse_cell_ref(attrs.r?)?;
        if row == 0 || col == 0 {
            return None;
        }
        let kind = attrs.t.unwrap_or("");
        if self_close {
            return Some(());
        }
        let mut value: Option<(usize, usize, bool)> = None; // <v> text range, preserve
        let mut inline: Option<(usize, usize)> = None; // <is><t> text range
        loop {
            self.skip_to_tag()?;
            self.pos += 1;
            match *self.b.get(self.pos)? {
                b'/' => {
                    self.pos -= 1;
                    self.close_tag(b"c")?;
                    break;
                }
                b'v' => {
                    self.pos += 1;
                    if value.is_some() || inline.is_some() || !self.name_ends() {
                        return None;
                    }
                    let (self_close, v_attrs, count) = self.cell_attrs()?;
                    self.elements += 1;
                    self.attributes += count;
                    if self_close || v_attrs.r.is_some() || v_attrs.t.is_some() {
                        return None;
                    }
                    let (start, end) = self.text()?;
                    self.close_tag(b"v")?;
                    value = Some((start, end, v_attrs.space == Some("preserve")));
                }
                b'f' => {
                    self.pos += 1;
                    if !self.name_ends() {
                        return None;
                    }
                    let (self_close, count) = self.tag_attrs()?;
                    self.elements += 1;
                    self.attributes += count;
                    if !self_close {
                        self.text()?;
                        self.close_tag(b"f")?;
                    }
                }
                b'i' => {
                    if !self.eat(b"is") || !self.name_ends() {
                        return None;
                    }
                    if kind != "inlineStr" || value.is_some() || inline.is_some() {
                        return None;
                    }
                    let (self_close, count) = self.tag_attrs()?;
                    self.elements += 1;
                    self.attributes += count;
                    if self_close {
                        return None;
                    }
                    self.skip_to_tag()?;
                    if !self.eat(b"<t") || !self.name_ends() {
                        return None;
                    }
                    let (t_close, t_attrs, count) = self.cell_attrs()?;
                    self.elements += 1;
                    self.attributes += count;
                    if t_close || t_attrs.r.is_some() || t_attrs.t.is_some() {
                        return None;
                    }
                    inline = Some(self.text()?);
                    self.close_tag(b"t")?;
                    self.skip_to_tag()?;
                    self.close_tag(b"is")?;
                }
                _ => return None,
            }
        }
        let cell = if let Some((start, end)) = inline {
            let raw = &self.s[start..end];
            if raw.is_empty() {
                return Some(());
            }
            self.text_cell(raw, start)
        } else if let Some((start, end, preserve)) = value {
            let decoded = xml_unescape_cow(&self.s[start..end]);
            let raw: &str = if preserve {
                decoded.as_ref()
            } else {
                decoded.trim()
            };
            match kind {
                "s" => {
                    let index: usize = raw.parse().ok()?;
                    if index >= self.shared_len {
                        return None;
                    }
                    FastCell::Shared(index as u32)
                }
                "" | "n" => match raw.parse::<f64>() {
                    Ok(f) => match num_to_cell(f) {
                        SheetCell::Integer(n) => FastCell::Int(n),
                        SheetCell::Float(f) => FastCell::Float(f),
                        _ => return None,
                    },
                    Err(_) => return Some(()),
                },
                _ => match xlsx_parse_cell(raw, kind, &[]) {
                    None => return Some(()),
                    Some(SheetCell::Integer(n)) => FastCell::Int(n),
                    Some(SheetCell::Float(f)) => FastCell::Float(f),
                    Some(SheetCell::Bool(b)) => FastCell::Bool(b),
                    Some(SheetCell::Error(e)) => FastCell::Error(e),
                    Some(SheetCell::Str(_)) => match &decoded {
                        Cow::Borrowed(_) => {
                            let offset = raw.as_ptr() as usize - self.s.as_ptr() as usize;
                            FastCell::Slice {
                                start: offset as u32,
                                end: (offset + raw.len()) as u32,
                            }
                        }
                        Cow::Owned(_) => {
                            self.owned.push(raw.to_string());
                            FastCell::Owned((self.owned.len() - 1) as u32)
                        }
                    },
                },
            }
        } else {
            return Some(());
        };
        if (row, col) <= self.last {
            self.sorted = false;
        }
        self.last = (row, col);
        self.cells.push((row, col, cell));
        Some(())
    }

    /// An inline-string cell's text (not trimmed, entities decoded).
    fn text_cell(&mut self, raw: &str, start: usize) -> FastCell {
        match xml_unescape_cow(raw) {
            Cow::Borrowed(_) => FastCell::Slice {
                start: start as u32,
                end: (start + raw.len()) as u32,
            },
            Cow::Owned(text) => {
                self.owned.push(text);
                FastCell::Owned((self.owned.len() - 1) as u32)
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::reader::xlsx_sheet_cells;

    fn scan(xml: &str, shared: &[String]) -> Option<SheetValues> {
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        let scan = scan_worksheet("sheet.xml", xml, shared.len(), &budget).unwrap()?;
        let mut values = SheetValues {
            xml: xml.to_string(),
            shared: shared.to_vec(),
            owned: scan.owned,
            cells: scan.cells,
            rows: 0,
            cols: 0,
            fast: true,
        };
        if !scan.sorted {
            normalise_order(&mut values.cells);
        }
        values.compute_extent();
        Some(values)
    }

    /// Render values as the full reader's `SheetCell` map for comparison.
    fn as_map(values: &SheetValues) -> Vec<((u32, u32), String)> {
        values
            .cells
            .iter()
            .map(|(row, col, cell)| {
                let v = match cell {
                    FastCell::Int(n) => SheetCell::Integer(*n),
                    FastCell::Float(f) => SheetCell::Float(*f),
                    FastCell::Bool(b) => SheetCell::Bool(*b),
                    FastCell::Error(e) => SheetCell::Error(e.clone()),
                    other => SheetCell::Str(values.text(other).to_string()),
                };
                ((*row, *col), v)
            })
            .map(|(pos, cell)| (pos, show(&cell)))
            .collect()
    }

    fn show(cell: &SheetCell) -> String {
        match cell {
            SheetCell::Integer(n) => format!("int {n}"),
            SheetCell::Float(f) => format!("float {f:?}"),
            SheetCell::Str(s) => format!("str {s:?}"),
            SheetCell::Bool(b) => format!("bool {b}"),
            SheetCell::Error(e) => format!("error {e:?}"),
        }
    }

    fn full_map(cells: HashMap<(u32, u32), SheetCell>) -> Vec<((u32, u32), String)> {
        let mut out: Vec<_> = cells.iter().map(|(pos, cell)| (*pos, show(cell))).collect();
        out.sort();
        out
    }

    fn wrap(body: &str) -> String {
        format!(
            "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dimension ref=\"A1\"/><sheetData>{body}</sheetData><pageMargins left=\"0.7\"/></worksheet>"
        )
    }

    fn assert_same(body: &str, shared: &[String]) {
        let xml = wrap(body);
        let fast = scan(&xml, shared).unwrap_or_else(|| panic!("fell back for {body}"));
        let full = full_map(xlsx_sheet_cells(&xml, shared, &[]).cells);
        assert_eq!(as_map(&fast), full, "{body}");
    }

    #[test]
    fn plain_shapes_match_the_full_reader() {
        let shared = vec!["zero".to_string(), "one &amp; two".to_string()];
        assert_same(
            r#"<row r="1" spans="1:3"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>1.5</v></c><c r="C1" s="3"><v>42</v></c></row>"#,
            &shared,
        );
        assert_same(
            r#"<row r="2"><c r="A2" t="inlineStr"><is><t xml:space="preserve"> a &lt; b </t></is></c><c r="B2" t="str"><v>x&amp;y</v></c><c r="C2" t="b"><v>1</v></c><c r="D2" t="e"><v>#DIV/0!</v></c><c r="E2" t="e"><v>#SPILL!</v></c></row>"#,
            &shared,
        );
        assert_same(
            r#"<row r="3"><c r="A3"><f>1+1</f><v>2</v></c><c r="B3" t="str"><f t="shared" si="0"/><v> padded </v></c><c r="C3" t="str"><v xml:space="preserve"> kept </v></c><c r="D3"/><c r="E3"><v>abc</v></c><c r="F3" t="str"><v></v></c><c r="G3"><v>1E3</v></c><c r="H3" t="d"><v>2020-01-01</v></c></row><row r="5"/>"#,
            &shared,
        );
        assert_same(
            "<row r=\"1\">\n  <c r=\"A1\" t=\"inlineStr\">\n    <is>\n      <t>x</t>\n    </is>\n  </c>\n</row >",
            &shared,
        );
    }

    #[test]
    fn out_of_order_and_repeated_cells_keep_the_last_value() {
        assert_same(
            r#"<row r="2"><c r="B2"><v>1</v></c></row><row r="1"><c r="A1"><v>2</v></c><c r="A1"><v>3</v></c></row>"#,
            &[],
        );
        let xml = wrap(
            r#"<row r="2"><c r="B2"><v>1</v></c></row><row r="1"><c r="A1"><v>2</v></c><c r="A1"><v>3</v></c></row>"#,
        );
        let values = scan(&xml, &[]).unwrap();
        assert_eq!(
            values.cells,
            vec![(1, 1, FastCell::Int(3)), (2, 2, FastCell::Int(1))]
        );
        assert_eq!((values.rows, values.cols), (2, 2));
    }

    #[test]
    fn unusual_shapes_fall_back_to_the_full_reader() {
        for body in [
            // rich inline text
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c></row>"#,
            // missing cell reference
            r#"<row r="1"><c><v>1</v></c></row>"#,
            // CDATA and comments
            r#"<row r="1"><c r="A1" t="str"><v><![CDATA[x]]></v></c></row>"#,
            r#"<row r="1"><!-- note --><c r="A1"><v>1</v></c></row>"#,
            // namespace-prefixed cell
            r#"<row r="1"><x:c r="A1"><x:v>1</x:v></x:c></row>"#,
            // out-of-range shared string
            r#"<row r="1"><c r="A1" t="s"><v>7</v></c></row>"#,
            // entity in the cell reference
            r#"<row r="1"><c r="&#65;1"><v>1</v></c></row>"#,
            // unknown child
            r#"<row r="1"><c r="A1"><extLst/><v>1</v></c></row>"#,
        ] {
            assert!(scan(&wrap(body), &[]).is_none(), "should fall back: {body}");
        }
    }

    #[test]
    fn malformed_markup_outside_sheet_data_is_still_rejected() {
        let xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData><pageMargins></worksheet>";
        let budget = ReadBudget::new(&ReadOptions::default()).unwrap();
        assert!(scan_worksheet("sheet.xml", xml, 0, &budget).is_err());
        let xml = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" t=\"str\"><v>a\u{1}b</v></c></row></sheetData></worksheet>";
        assert!(scan_worksheet("sheet.xml", xml, 0, &budget).is_err());
    }

    #[test]
    fn empty_sheet_data_has_no_cells() {
        let values = scan("<worksheet><sheetData/></worksheet>", &[]).unwrap();
        assert!(values.cells.is_empty());
        assert_eq!((values.rows, values.cols), (0, 0));
    }
}
