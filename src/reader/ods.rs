//! OpenDocument spreadsheet reading.

use super::*;

pub(super) fn read_ods(path: &str, options: &ReadOptions) -> Result<Vec<WorkbookSheet>, String> {
    ReadBudget::new(options)?.check()?;
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    let mut budget = ReadBudget::new(options)?;
    validate_zip_archive_with_budget(&mut archive, &mut budget)?;
    let xml = zip_read_text_with_budget(&mut archive, "content.xml", &budget)?;
    budget.check()?;
    Ok(ods_parse(&xml))
}

pub(super) fn ods_parse(xml: &str) -> Vec<WorkbookSheet> {
    let mut iter = XmlIter::new(xml);
    let mut sheets: Vec<WorkbookSheet> = vec![];
    let mut in_sheet = false;
    let mut row: u32 = 0;
    let mut col: u32 = 0;
    let mut in_text_p = false;
    let mut cell_text = String::new();
    let mut pending_cell: Option<OdsCellState> = None;
    // `table:number-*-repeated`: ODS's sparse-representation mechanism —
    // one <table-row>/<table-cell> element stands for N identical rows/
    // columns (LibreOffice uses this heavily, not just for trailing empty
    // runs but for any horizontal/vertical run of matching cells, so
    // real data routinely follows a repeated-empty block). Only the first
    // copy's content is ever written (matching emit_ods_cell's existing
    // convention); these track how far to advance row/col for the *next*
    // element so later real cells land at the correct coordinates instead
    // of being shifted left/up by the width of the skipped repeat. Kept
    // as an arithmetic skip, not a literal expansion loop, so a
    // pathological number-rows-repeated="1048576" costs O(1), not O(n).
    let mut row_repeat: u32 = 1;
    let mut col_repeat: u32 = 1;

    while let Some(ev) = iter.next_ev() {
        match &ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "table" => {
                        let name = attr_get(attrs, "name").unwrap_or("sheet1").to_lowercase();
                        sheets.push(WorkbookSheet {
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
                        });
                        in_sheet = true;
                        row = 0;
                        col = 0;
                        row_repeat = 1;
                    }
                    "table-row" if in_sheet => {
                        row += row_repeat;
                        col = 0;
                        col_repeat = 1;
                        pending_cell = None;
                        row_repeat = attr_get(attrs, "number-rows-repeated")
                            .and_then(|v| v.parse().ok())
                            .filter(|n| *n >= 1)
                            .unwrap_or(1);
                    }
                    "table-cell" | "covered-table-cell" if in_sheet => {
                        if let Some(state) = pending_cell.take() {
                            emit_ods_cell(&mut sheets, state);
                        }
                        col += col_repeat;
                        col_repeat = attr_get(attrs, "number-columns-repeated")
                            .and_then(|v| v.parse().ok())
                            .filter(|n| *n >= 1)
                            .unwrap_or(1);
                        let cell_type = attr_get(attrs, "value-type").unwrap_or("").to_string();
                        // Dates and times carry their value in their own attribute.
                        let value_attr = match cell_type.as_str() {
                            "date" => "date-value",
                            "time" => "time-value",
                            _ => "value",
                        };
                        let val_attr = attr_get(attrs, value_attr).unwrap_or("").to_string();
                        let bool_attr = attr_get(attrs, "boolean-value").unwrap_or("").to_string();
                        cell_text.clear();
                        in_text_p = false;

                        // Merge span attrs only ever appear on the anchor
                        // `table-cell`, never `covered-table-cell`
                        // (Milestone B6c2).
                        if local == "table-cell" {
                            let cols_spanned: u32 = attr_get(attrs, "number-columns-spanned")
                                .and_then(|v| v.parse().ok())
                                .unwrap_or(1);
                            let rows_spanned: u32 = attr_get(attrs, "number-rows-spanned")
                                .and_then(|v| v.parse().ok())
                                .unwrap_or(1);
                            if (cols_spanned > 1 || rows_spanned > 1)
                                && let Some(sheet) = sheets.last_mut()
                            {
                                sheet.merged_ranges.push((
                                    (row, col),
                                    (row + rows_spanned - 1, col + cols_spanned - 1),
                                ));
                            }
                        }

                        let make_state = || OdsCellState {
                            row,
                            col,
                            cell_type,
                            val_attr,
                            bool_attr,
                            text: String::new(),
                        };
                        if matches!(ev, Ev::SelfClose(_, _)) {
                            emit_ods_cell(&mut sheets, make_state());
                            pending_cell = None;
                        } else {
                            pending_cell = Some(make_state());
                        }
                    }
                    "p" if in_sheet => {
                        in_text_p = true;
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "table" => {
                        in_sheet = false;
                    }
                    "table-cell" | "covered-table-cell" if in_sheet => {
                        if let Some(ref mut state) = pending_cell {
                            state.text.clone_from(&cell_text);
                        }
                        if let Some(state) = pending_cell.take() {
                            emit_ods_cell(&mut sheets, state);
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
                if in_sheet && in_text_p {
                    cell_text.push_str(text);
                }
            }
        }
    }
    sheets
}

pub(super) struct OdsCellState {
    pub(super) row: u32,
    pub(super) col: u32,
    pub(super) cell_type: String,
    pub(super) val_attr: String,
    pub(super) bool_attr: String,
    pub(super) text: String,
}

pub(super) fn emit_ods_cell(sheets: &mut [WorkbookSheet], state: OdsCellState) {
    let sheet = match sheets.last_mut() {
        Some(s) => s,
        None => return,
    };
    let cell = ods_make_cell(&state);
    if let Some(c) = cell {
        // Only write the first column for repeated cells (the rest are assumed identical/empty)
        if let Some(code) = ods_date_number_format(&state.cell_type, &c) {
            sheet
                .cell_number_formats
                .insert((state.row, state.col), code.to_string());
        }
        sheet.cells.insert((state.row, state.col), c);
    }
    // Additional repeated columns: skip (usually trailing empties)
}

pub(super) fn ods_make_cell(s: &OdsCellState) -> Option<SheetCell> {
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
