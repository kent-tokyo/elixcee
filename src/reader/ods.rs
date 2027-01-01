//! OpenDocument spreadsheet reading.

use super::*;

pub(super) fn read_ods(path: &str, options: &ReadOptions) -> Result<Vec<WorkbookSheet>, String> {
    ReadBudget::new(options)?.check()?;
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    let mut budget = ReadBudget::new(options)?;
    validate_zip_archive_with_budget(&mut archive, &mut budget)?;
    // `content.xml` is the whole workbook, so it is checked against the XML
    // limits as it is parsed rather than tokenized twice.
    let xml = zip_read_text_unvalidated_with_budget(&mut archive, "content.xml", &budget)?;
    budget.check()?;
    let validator = XmlBudgetValidator::within("content.xml", &xml, &budget.limits)?;
    ods_parse_validating(&xml, budget.limits.max_sheet_cells, Some(validator))
}

const MAX_ROW: u32 = 1_048_576;
const MAX_COL: u32 = 16_384;

#[cfg(test)]
pub(super) fn ods_parse(xml: &str, max_cells: usize) -> Result<Vec<WorkbookSheet>, String> {
    ods_parse_validating(xml, max_cells, None)
}

pub(super) fn ods_parse_validating<'xml>(
    xml: &'xml str,
    max_cells: usize,
    mut validator: Option<XmlBudgetValidator<'xml>>,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut iter = XmlIter::new(xml);
    let mut sheets: Vec<WorkbookSheet> = vec![];
    let mut in_sheet = false;
    let mut row: u32 = 0;
    let mut col: u32 = 0;
    let mut in_text_p = false;
    let mut paragraphs = 0usize;
    let mut annotation_depth = 0usize;
    let mut cell_text = String::new();
    let mut pending_cell: Option<OdsCellState> = None;
    // `table:number-*-repeated`: ODS's sparse-representation mechanism — one
    // <table-row>/<table-cell> element stands for N identical rows/columns.
    // A cell with content is written to every position it stands for; empty
    // ones only advance the position, so a repeated-empty block costs O(1).
    let mut row_repeat: u32 = 1;
    let mut col_repeat: u32 = 1;

    while let Some(ev) = iter.next_ev() {
        if let Some(validator) = &mut validator {
            validator.observe(&ev)?;
        }
        match &ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                let local = tag.rsplit(':').next().unwrap_or(tag);
                let self_closing = matches!(ev, Ev::SelfClose(_, _));
                // A cell comment's own paragraphs are not the cell's text.
                if local == "annotation" && !self_closing {
                    annotation_depth += 1;
                }
                if annotation_depth > 0 {
                    continue;
                }
                match local {
                    "table" => {
                        let name = attr_get(attrs, "name").unwrap_or("sheet1");
                        sheets.push(empty_sheet(xml_unescape_cow(name).into_owned()));
                        in_sheet = true;
                        row = 0;
                        col = 0;
                        row_repeat = 1;
                    }
                    "table-row" if in_sheet => {
                        row = row.saturating_add(row_repeat);
                        col = 0;
                        col_repeat = 1;
                        pending_cell = None;
                        row_repeat = repeat_count(attrs, "number-rows-repeated");
                    }
                    "table-cell" | "covered-table-cell" if in_sheet => {
                        if let Some(state) = pending_cell.take() {
                            emit_ods_cell(&mut sheets, state, max_cells)?;
                        }
                        col = col.saturating_add(col_repeat);
                        col_repeat = repeat_count(attrs, "number-columns-repeated");
                        let cell_type = attr_get(attrs, "value-type").unwrap_or("").to_string();
                        // Dates and times carry their value in their own attribute.
                        let value_attr = match cell_type.as_str() {
                            "date" => "date-value",
                            "time" => "time-value",
                            _ => "value",
                        };
                        let val_attr = attr_get(attrs, value_attr).unwrap_or("").to_string();
                        let bool_attr = attr_get(attrs, "boolean-value").unwrap_or("").to_string();
                        let formula = attr_get(attrs, "formula")
                            .and_then(|f| odf_formula_to_excel(&xml_unescape_cow(f)));
                        let is_error = attrs
                            .iter()
                            .any(|a| a.name == "calcext:value-type" && a.value == "error");
                        let string_value = attr_get(attrs, "string-value")
                            .map(|v| xml_unescape_cow(v).into_owned());
                        cell_text.clear();
                        paragraphs = 0;
                        in_text_p = false;

                        // Merge span attrs only ever appear on the anchor
                        // `table-cell`, never `covered-table-cell`
                        // (Milestone B6c2).
                        if local == "table-cell" {
                            let cols_spanned = repeat_count(attrs, "number-columns-spanned");
                            let rows_spanned = repeat_count(attrs, "number-rows-spanned");
                            if (cols_spanned > 1 || rows_spanned > 1)
                                && let Some(sheet) = sheets.last_mut()
                            {
                                sheet.merged_ranges.push((
                                    (row, col),
                                    (
                                        row.saturating_add(rows_spanned - 1).min(MAX_ROW),
                                        col.saturating_add(cols_spanned - 1).min(MAX_COL),
                                    ),
                                ));
                            }
                        }

                        let state = OdsCellState {
                            row,
                            col,
                            row_repeat,
                            col_repeat,
                            cell_type,
                            val_attr,
                            bool_attr,
                            text: string_value.unwrap_or_default(),
                            formula,
                            is_error,
                        };
                        if self_closing {
                            emit_ods_cell(&mut sheets, state, max_cells)?;
                            pending_cell = None;
                        } else {
                            pending_cell = Some(state);
                        }
                    }
                    "p" if in_sheet => {
                        if paragraphs > 0 {
                            cell_text.push('\n');
                        }
                        paragraphs += 1;
                        in_text_p = !self_closing;
                    }
                    "s" if in_text_p => {
                        let count = repeat_count(attrs, "c").min(32_767);
                        cell_text.extend(std::iter::repeat_n(' ', count as usize));
                    }
                    "tab" if in_text_p => cell_text.push('\t'),
                    "line-break" if in_text_p => cell_text.push('\n'),
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.rsplit(':').next().unwrap_or(tag);
                if local == "annotation" {
                    annotation_depth = annotation_depth.saturating_sub(1);
                    continue;
                }
                if annotation_depth > 0 {
                    continue;
                }
                match local {
                    "table" => {
                        in_sheet = false;
                    }
                    "table-cell" | "covered-table-cell" if in_sheet => {
                        if let Some(mut state) = pending_cell.take() {
                            if paragraphs > 0 {
                                state.text.clone_from(&cell_text);
                            }
                            emit_ods_cell(&mut sheets, state, max_cells)?;
                        }
                        in_text_p = false;
                    }
                    "p" => {
                        in_text_p = false;
                    }
                    _ => {}
                }
            }
            Ev::Text(text) => {
                if in_sheet && in_text_p && annotation_depth == 0 {
                    cell_text.push_str(&xml_unescape_cow(text));
                }
            }
        }
    }
    Ok(sheets)
}

fn repeat_count(attrs: &[Attr<'_>], name: &str) -> u32 {
    attr_get(attrs, name)
        .and_then(|v| v.parse().ok())
        .filter(|n| *n >= 1)
        .unwrap_or(1)
}

fn empty_sheet(name: String) -> WorkbookSheet {
    WorkbookSheet {
        name,
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }
}

pub(super) struct OdsCellState {
    pub(super) row: u32,
    pub(super) col: u32,
    pub(super) row_repeat: u32,
    pub(super) col_repeat: u32,
    pub(super) cell_type: String,
    pub(super) val_attr: String,
    pub(super) bool_attr: String,
    pub(super) text: String,
    pub(super) formula: Option<String>,
    pub(super) is_error: bool,
}

pub(super) fn emit_ods_cell(
    sheets: &mut [WorkbookSheet],
    state: OdsCellState,
    max_cells: usize,
) -> Result<(), String> {
    let Some(sheet) = sheets.last_mut() else {
        return Ok(());
    };
    let cell = ods_make_cell(&state);
    if cell.is_none() && state.formula.is_none() {
        return Ok(());
    }
    let last_row = state.row.saturating_add(state.row_repeat - 1).min(MAX_ROW);
    let last_col = state.col.saturating_add(state.col_repeat - 1).min(MAX_COL);
    if state.row > last_row || state.col > last_col {
        return Ok(());
    }
    let count = u64::from(last_row - state.row + 1) * u64::from(last_col - state.col + 1);
    let used = sheet.cells.len().max(sheet.formulas.len()) as u64;
    if used.saturating_add(count) > max_cells as u64 {
        return Err(format!(
            "sheet has too many cells: {} (more than {max_cells})",
            sheet.name
        ));
    }
    let format = cell
        .as_ref()
        .and_then(|c| ods_date_number_format(&state.cell_type, c));
    for row in state.row..=last_row {
        for col in state.col..=last_col {
            if let Some(code) = format {
                sheet
                    .cell_number_formats
                    .insert((row, col), code.to_string());
            }
            if let Some(formula) = &state.formula {
                sheet.formulas.insert((row, col), formula.clone());
            }
            if let Some(cell) = &cell {
                sheet.cells.insert((row, col), cell.clone());
            }
        }
    }
    Ok(())
}

pub(super) fn ods_make_cell(s: &OdsCellState) -> Option<SheetCell> {
    if s.is_error {
        return s
            .text
            .parse::<ExcelError>()
            .ok()
            .map(SheetCell::Error)
            .or_else(|| (!s.text.is_empty()).then(|| SheetCell::Str(s.text.clone().into())));
    }
    match s.cell_type.as_str() {
        "float" | "percentage" | "currency" => {
            let f: f64 = s.val_attr.parse().ok()?;
            Some(num_to_cell(f))
        }
        "string" => {
            if s.text.is_empty() {
                None
            } else {
                Some(SheetCell::Str(s.text.clone().into()))
            }
        }
        "boolean" => Some(SheetCell::Bool(s.bool_attr == "true")),
        "date" => ods_date_serial(&s.val_attr).map(num_to_cell),
        "time" => ods_duration_days(&s.val_attr).map(num_to_cell),
        _ => None, // empty / formula result not available / etc.
    }
}

/// An OpenFormula `table:formula` value (`of:=SUM([.A1:.B2];1)`) in Excel
/// syntax without the leading `=` (`SUM(A1:B2,1)`). `None` for anything with
/// no Excel equivalent (external references, LibreOffice-only functions); the
/// cell then keeps its cached value only.
pub(super) fn odf_formula_to_excel(formula: &str) -> Option<String> {
    let (body, native) = if let Some(rest) = formula.strip_prefix("msoxl:=") {
        (rest, true)
    } else {
        let rest = formula
            .strip_prefix("of:=")
            .or_else(|| formula.strip_prefix("oooc:="))
            .or_else(|| formula.strip_prefix('='))?;
        (rest, false)
    };
    if native {
        return Some(body.to_string());
    }
    let chars: Vec<char> = body.chars().collect();
    let mut out = String::with_capacity(body.len());
    let mut braces = 0usize;
    let mut i = 0;
    while i < chars.len() {
        match chars[i] {
            '"' => {
                // A string literal, with `""` for a quote, copied through.
                let mut end = i + 1;
                loop {
                    match chars.get(end)? {
                        '"' if chars.get(end + 1) == Some(&'"') => end += 2,
                        '"' => break,
                        _ => end += 1,
                    }
                }
                out.extend(&chars[i..=end]);
                i = end + 1;
                continue;
            }
            '[' => {
                let mut end = i + 1;
                let mut quoted = false;
                loop {
                    match chars.get(end)? {
                        '\'' => quoted = !quoted,
                        ']' if !quoted => break,
                        _ => {}
                    }
                    end += 1;
                }
                let inner: String = chars[i + 1..end].iter().collect();
                out.push_str(&odf_reference(&inner)?);
                i = end + 1;
                continue;
            }
            '#' => {
                // An error literal such as `#REF!`, `#N/A` or `#NAME?`.
                out.push('#');
                i += 1;
                while i < chars.len() && (chars[i].is_ascii_alphanumeric() || chars[i] == '/') {
                    out.push(chars[i]);
                    i += 1;
                }
                if matches!(chars.get(i), Some('!' | '?')) {
                    out.push(chars[i]);
                    i += 1;
                }
                continue;
            }
            '{' => {
                braces += 1;
                out.push('{');
            }
            '}' => {
                braces = braces.saturating_sub(1);
                out.push('}');
            }
            ';' => out.push(','),
            '|' if braces > 0 => out.push(';'),
            '~' => out.push(','),
            '!' => out.push(' '),
            c if c.is_alphabetic() || c == '_' => {
                let start = i;
                while i < chars.len()
                    && (chars[i].is_alphanumeric() || matches!(chars[i], '_' | '.'))
                {
                    i += 1;
                }
                let word: String = chars[start..i].iter().collect();
                if chars.get(i) == Some(&'(') {
                    let upper = word.to_ascii_uppercase();
                    if upper.starts_with("ORG.") {
                        return None;
                    }
                    let name = ["COM.MICROSOFT.", "LEGACY."]
                        .iter()
                        .find(|prefix| upper.starts_with(*prefix))
                        .map_or(word.as_str(), |prefix| &word[prefix.len()..]);
                    out.push_str(name);
                } else {
                    out.push_str(&word);
                }
                continue;
            }
            c => out.push(c),
        }
        i += 1;
    }
    Some(out)
}

/// The inside of an OpenFormula `[...]` reference (`.A1`, `$'My data'.A1:.B2`).
fn odf_reference(inner: &str) -> Option<String> {
    // External documents (`'file:///…'#$Sheet.A1`) have no equivalent here.
    if inner.contains('#') {
        return None;
    }
    let mut quoted = false;
    let split = inner.char_indices().find_map(|(at, c)| match c {
        '\'' => {
            quoted = !quoted;
            None
        }
        ':' if !quoted => Some(at),
        _ => None,
    });
    let (first, second) = match split {
        Some(at) => (&inner[..at], Some(&inner[at + 1..])),
        None => (inner, None),
    };
    let (sheet, cell) = first.rsplit_once('.')?;
    let sheet = sheet.strip_prefix('$').unwrap_or(sheet);
    let mut out = String::new();
    if !sheet.is_empty() {
        let plain = sheet.chars().all(|c| c.is_alphanumeric() || c == '_');
        if plain || sheet.starts_with('\'') {
            out.push_str(sheet);
        } else {
            out.push('\'');
            out.push_str(sheet);
            out.push('\'');
        }
        out.push('!');
    }
    out.push_str(cell);
    if let Some(second) = second {
        let (other, cell) = second.rsplit_once('.')?;
        let other = other.strip_prefix('$').unwrap_or(other);
        // A range across sheets is not converted.
        if !other.is_empty() && other != sheet {
            return None;
        }
        out.push(':');
        out.push_str(cell);
    }
    Some(out)
}

/// The number format a date/time cell read from `.ods` gets, so the value is
/// still shown (and typed) as a date, like the `.xls` reader does.
pub(super) fn ods_date_number_format(cell_type: &str, cell: &SheetCell) -> Option<&'static str> {
    let serial = match cell {
        SheetCell::Integer(n) => *n as f64,
        SheetCell::Float(f) => *f,
        _ => return None,
    };
    match cell_type {
        "date" if serial.fract() == 0.0 => Some("yyyy-mm-dd"),
        "date" => Some("yyyy-mm-dd hh:mm:ss"),
        "time" if (0.0..1.0).contains(&serial) => Some("hh:mm:ss"),
        "time" => Some("[h]:mm:ss"),
        _ => None,
    }
}

/// Days from 1970-01-01 to a proleptic Gregorian date (Howard Hinnant's
/// `days_from_civil`).
pub(crate) fn days_from_civil(year: i64, month: u32, day: u32) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = year.div_euclid(400);
    let yoe = year - era * 400;
    let month = i64::from(month);
    let doy = (153 * (if month > 2 { month - 3 } else { month + 9 }) + 2) / 5 + i64::from(day) - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

/// An `office:date-value` (`2026-11-01` or `2026-11-01T12:30:00.5`) as an
/// Excel 1900-system serial. `None` for anything unparseable or before
/// 1900-01-01 (Excel has no serial for it).
pub(super) fn ods_date_serial(value: &str) -> Option<f64> {
    let (date, time) = match value.split_once('T') {
        Some((date, time)) => (date, Some(time)),
        None => (value, None),
    };
    let mut parts = date.splitn(3, '-');
    let year: i64 = parts.next()?.parse().ok()?;
    let month: u32 = parts.next()?.parse().ok()?;
    let day: u32 = parts.next()?.get(..2)?.parse().ok()?;
    if !(1..=12).contains(&month)
        || day == 0
        || day > crate::types::days_in_month(year as i32, month)
    {
        return None;
    }
    // Serial 25569 is 1970-01-01; serials before 1900-03-01 are one lower
    // because Excel counts the fictitious 1900-02-29.
    let mut serial = days_from_civil(year, month, day) + 25_569;
    if serial < 61 {
        serial -= 1;
    }
    if serial < 1 {
        return None;
    }
    let mut serial = serial as f64;
    if let Some(time) = time {
        let time = time.trim_end_matches('Z');
        let mut fields = time.splitn(3, ':');
        let hours: f64 = fields.next()?.parse().ok()?;
        let minutes: f64 = fields.next().unwrap_or("0").parse().ok()?;
        let seconds: f64 = fields.next().unwrap_or("0").parse().ok()?;
        serial += (hours * 3600.0 + minutes * 60.0 + seconds) / 86_400.0;
    }
    Some(serial)
}

/// An `office:time-value` ISO 8601 duration (`PT12H30M00S`, `P1DT2H`,
/// `-PT1H`) in days.
pub(super) fn ods_duration_days(value: &str) -> Option<f64> {
    let (negative, rest) = match value.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, value),
    };
    let rest = rest.strip_prefix('P')?;
    let mut seconds = 0.0f64;
    let mut in_time = false;
    let mut number = String::new();
    let mut seen = false;
    for c in rest.chars() {
        match c {
            'T' => in_time = true,
            '0'..='9' | '.' | ',' => number.push(if c == ',' { '.' } else { c }),
            unit => {
                let n: f64 = number.parse().ok()?;
                number.clear();
                seen = true;
                seconds += n * match (in_time, unit) {
                    (false, 'Y') => 365.0 * 86_400.0,
                    (false, 'M') => 30.0 * 86_400.0,
                    (false, 'W') => 7.0 * 86_400.0,
                    (false, 'D') => 86_400.0,
                    (true, 'H') => 3600.0,
                    (true, 'M') => 60.0,
                    (true, 'S') => 1.0,
                    _ => return None,
                };
            }
        }
    }
    if !number.is_empty() || !seen {
        return None;
    }
    let days = seconds / 86_400.0;
    Some(if negative { -days } else { days })
}

// ── Milestone B6c2: merged-range parsing ────────────────────────────────

// ── Buffer-API resolution: read_workbook_from_bytes ─────────────────────────

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn repeated_cells_rows_and_formulas_are_all_read() {
        let xml = r#"<office:document-content><table:table table:name="Data">
<table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="3" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell><table:table-cell table:formula="of:=SUM([.A1:.C1];1)" office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell></table:table-row>
<table:table-row table:number-rows-repeated="1048000"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>
<table:table-row><table:table-cell office:value-type="string"><office:annotation><text:p>note</text:p></office:annotation><text:p>a<text:s text:c="2"/>b<text:line-break/>c</text:p><text:p>d &amp; e</text:p></table:table-cell></table:table-row>
</table:table></office:document-content>"#;
        let sheets = ods_parse(xml, 1_000).unwrap();
        let sheet = &sheets[0];
        assert_eq!(sheet.name, "Data");
        for row in 1..=2 {
            for col in 1..=3 {
                assert_eq!(sheet.cells[&(row, col)], SheetCell::Integer(1));
            }
            assert_eq!(sheet.formulas[&(row, 4)], "SUM(A1:C1,1)");
        }
        assert_eq!(
            sheet.cells[&(1_048_003, 1)],
            SheetCell::Str("a  b\nc\nd & e".into())
        );
    }

    #[test]
    fn a_huge_repeat_of_values_is_refused_before_expanding() {
        let xml = r#"<table:table table:name="s"><table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="16384" office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
        let error = ods_parse(xml, 1_000).map(|_| ()).unwrap_err();
        assert!(error.contains("too many cells"), "{error}");
    }

    #[test]
    fn open_formula_becomes_excel_syntax() {
        for (odf, excel) in [
            ("of:=[.A1]+[.$B$2]", "A1+$B$2"),
            (
                "of:=SUM([$Sheet2.A1:.B2];\"a;[x]\")",
                "SUM(Sheet2!A1:B2,\"a;[x]\")",
            ),
            ("of:=['My data'.A1]", "'My data'!A1"),
            ("of:=SUM([.A:.A])", "SUM(A:A)"),
            ("of:={1;2|3;4}", "{1,2;3,4}"),
            ("of:=COM.MICROSOFT.CONCAT([.A1];#N/A)", "CONCAT(A1,#N/A)"),
            ("of:=1/0", "1/0"),
        ] {
            assert_eq!(odf_formula_to_excel(odf).as_deref(), Some(excel), "{odf}");
        }
        for odf in [
            "of:=['file:///tmp/x.ods'#$Sheet1.A1]",
            "of:=ORG.OPENOFFICE.CONVERT(1)",
            "of:=SUM([$One.A1:$Two.A1])",
        ] {
            assert_eq!(odf_formula_to_excel(odf), None, "{odf}");
        }
    }
}
