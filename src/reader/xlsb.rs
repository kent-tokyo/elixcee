//! Native reader for Excel binary workbooks (`.xlsb`, [MS-XLSB]).
//!
//! An `.xlsb` file is the same ZIP package layout as `.xlsx`, but its parts
//! (`xl/workbook.bin`, `xl/worksheets/sheetN.bin`, `xl/sharedStrings.bin`,
//! `xl/styles.bin`) are streams of binary records instead of XML. This module
//! reads cell values, formula text (decoded from the parsed-token form,
//! including shared formulas), each cell's number format, sheet visibility and
//! merged ranges. Styles beyond the number format, comments, tables and other
//! objects are not imported; saving always writes `.xlsx`/`.xlsm`/`.ods`.
//!
//! It replaced calamine for `.xlsb`, so this format needs no optional feature.

use elixcee_types::Text;
use std::collections::HashMap;
use std::io::{Read, Seek};

use elixcee_types::ExcelError;
use zip::ZipArchive;

use super::ptg::{self, Dialect, FormulaContext, PTG_EXP, utf16};
use super::source::Source;
use super::{
    BudgetedRead, MergeRect, ReadBudget, ReadOptions, SheetCell, WorkbookSheet, num_to_cell,
    resolve_number_format, resolve_xlsx_target, validate_shared_strings_within,
    validate_sheet_model_within, validate_workbook_model_count, validate_zip_archive_with_budget,
    xlsx_worksheet_rels, zip_entry_by_part_name, zip_part_name, zip_read_text_with_budget,
};

// Record types ([MS-XLSB] 2.3.2) this reader acts on.
const BRT_ROW_HDR: u16 = 0x0000;
const BRT_CELL_BLANK: u16 = 0x0001;
const BRT_CELL_RK: u16 = 0x0002;
const BRT_CELL_ERROR: u16 = 0x0003;
const BRT_CELL_BOOL: u16 = 0x0004;
const BRT_CELL_REAL: u16 = 0x0005;
const BRT_CELL_ST: u16 = 0x0006;
const BRT_CELL_ISST: u16 = 0x0007;
const BRT_FMLA_STRING: u16 = 0x0008;
const BRT_FMLA_NUM: u16 = 0x0009;
const BRT_FMLA_BOOL: u16 = 0x000A;
const BRT_FMLA_ERROR: u16 = 0x000B;
const BRT_SHORT_BLANK: u16 = 0x000C;
const BRT_SHORT_ISST: u16 = 0x0012;
const BRT_SST_ITEM: u16 = 0x0013;
const BRT_FMT: u16 = 0x002C;
const BRT_XF: u16 = 0x002F;
const BRT_NAME: u16 = 0x0027;
const BRT_CELL_RSTRING: u16 = 0x003E;
const BRT_WB_PROP: u16 = 0x0099;
const BRT_BUNDLE_SH: u16 = 0x009C;
const BRT_MERGE_CELL: u16 = 0x00B0;
const BRT_EXTERN_SHEET: u16 = 0x016A;
const BRT_ARR_FMLA: u16 = 0x01AA;
const BRT_SHR_FMLA: u16 = 0x01AB;
const BRT_BEGIN_CELL_XFS: u16 = 0x0269;
const BRT_END_CELL_XFS: u16 = 0x026A;

/// Largest row and column index (0-based) a worksheet can hold.
const MAX_ROW: u32 = 1_048_575;
const MAX_COL: u32 = 16_383;

/// Reads every worksheet of the `.xlsb` package at `path`.
/// Returns the sheets and whether the workbook uses the 1904 date system.
pub(super) fn read_xlsb(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<(Vec<WorkbookSheet>, bool), String> {
    let path = &source.to_string();
    let mut budget = ReadBudget::new(options)?;
    budget.check()?;
    let mut archive = ZipArchive::new(source.open()?).map_err(|e| format!("{path}: {e}"))?;
    validate_zip_archive_with_budget(&mut archive, &mut budget)?;

    let rels_xml = zip_read_text_with_budget(&mut archive, "xl/_rels/workbook.bin.rels", &budget)?;
    let rels = xlsx_worksheet_rels(&rels_xml)?;
    let workbook = parse_workbook(&read_part(&mut archive, "xl/workbook.bin", &budget)?)?;
    validate_workbook_model_count(workbook.sheets.len())?;

    let strings = match read_optional_part(&mut archive, "xl/sharedStrings.bin", &budget)? {
        Some(bytes) => parse_shared_strings(&bytes)?,
        None => Vec::new(),
    };
    validate_shared_strings_within(&strings, &budget.limits)?;
    let styles = match read_optional_part(&mut archive, "xl/styles.bin", &budget)? {
        Some(bytes) => parse_styles(&bytes)?,
        None => Styles::default(),
    };

    let context = FormulaContext {
        dialect: Dialect::Xlsb,
        sheets: &workbook.extern_sheets,
        names: &workbook.names,
        extern_names: &[],
        biff5_sheets: &[],
        codepage: 0,
    };
    let mut sheets = Vec::new();
    for bundle in &workbook.sheets {
        // Chart, dialog and macro sheets have a relationship of another type
        // and no cells to import.
        let Some(target) = bundle.rel_id.as_deref().and_then(|id| rels.get(id)) else {
            continue;
        };
        let part = resolve_xlsx_target(target)?;
        let bytes = read_part(&mut archive, &part, &budget)?;
        budget.check()?;
        let data = parse_worksheet(&bytes, &strings, &context)?;
        validate_sheet_model_within(
            &bundle.name,
            data.cells.len(),
            data.merges.len(),
            &budget.limits,
        )?;
        let cell_number_formats = data
            .styles
            .iter()
            .filter_map(|(&key, &xf)| {
                let fmt = *styles.xf_formats.get(xf as usize)?;
                resolve_number_format(u32::from(fmt), &styles.custom_formats)
                    .filter(|code| !code.eq_ignore_ascii_case("General"))
                    .map(|code| (key, code))
            })
            .collect();
        sheets.push(WorkbookSheet {
            name: bundle.name.clone(),
            cells: data.cells,
            sheet_id: None,
            workbook_rel_id: None,
            source_part_name: None,
            merged_ranges: data.merges,
            hidden_rows: Vec::new(),
            hidden_columns: Vec::new(),
            raw_style_indices: HashMap::new(),
            formulas: data.formulas,
            cell_number_formats,
            sheet_state: match bundle.state {
                1 => Some("hidden".to_string()),
                2 => Some("veryHidden".to_string()),
                _ => None,
            },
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
    }
    Ok((sheets, workbook.date1904))
}

/// Whether the `.xlsb` workbook at `path` uses the 1904 date system
/// (`BrtWbProp.f1904`).
pub(super) fn date1904_for_path(path: &str) -> Result<bool, String> {
    let budget = ReadBudget::new(&ReadOptions::default())?;
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("{path}: {e}"))?;
    let bytes = read_part(&mut archive, "xl/workbook.bin", &budget)?;
    let mut records = Records::new(&bytes);
    while let Some((typ, body)) = records.next_record()? {
        if typ == BRT_WB_PROP {
            return Ok(body.first().is_some_and(|flags| flags & 1 != 0));
        }
    }
    Ok(false)
}

fn read_part<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    budget: &ReadBudget,
) -> Result<Vec<u8>, String> {
    let entry = zip_entry_by_part_name(archive, name)?;
    let max_bytes = budget.limits.max_zip_entry_bytes;
    let mut bytes = Vec::with_capacity(entry.size().min(max_bytes) as usize);
    BudgetedRead {
        inner: entry.take(max_bytes),
        budget,
    }
    .read_to_end(&mut bytes)
    .map_err(|e| format!("{name}: {e}"))?;
    Ok(bytes)
}

fn read_optional_part<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    budget: &ReadBudget,
) -> Result<Option<Vec<u8>>, String> {
    if zip_part_name(archive, name).is_none() {
        return Ok(None);
    }
    read_part(archive, name, budget).map(Some)
}

// ── Record stream ───────────────────────────────────────────────────────────

/// Iterates the `(type, body)` records of a binary part ([MS-XLSB] 2.1.4):
/// a 1–2 byte type and a 1–4 byte length, each 7 bits per byte with the high
/// bit marking that another byte follows.
struct Records<'a> {
    data: &'a [u8],
    pos: usize,
}

impl<'a> Records<'a> {
    fn new(data: &'a [u8]) -> Self {
        Self { data, pos: 0 }
    }

    fn byte(&mut self) -> Result<u8, String> {
        let b = *self
            .data
            .get(self.pos)
            .ok_or_else(|| "xlsb: record header is truncated".to_string())?;
        self.pos += 1;
        Ok(b)
    }

    fn next_record(&mut self) -> Result<Option<(u16, &'a [u8])>, String> {
        if self.pos >= self.data.len() {
            return Ok(None);
        }
        let first = self.byte()?;
        let typ = if first & 0x80 != 0 {
            u16::from(first & 0x7F) | (u16::from(self.byte()? & 0x7F) << 7)
        } else {
            u16::from(first)
        };
        let mut len = 0usize;
        for i in 0..4 {
            let b = self.byte()?;
            len |= usize::from(b & 0x7F) << (7 * i);
            if b & 0x80 == 0 {
                break;
            }
        }
        let end = self
            .pos
            .checked_add(len)
            .filter(|&end| end <= self.data.len())
            .ok_or_else(|| format!("xlsb: record 0x{typ:04X} runs past the end of its part"))?;
        let body = &self.data[self.pos..end];
        self.pos = end;
        Ok(Some((typ, body)))
    }
}

fn u16_at(buf: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(buf.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(buf: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(buf.get(at..at + 4)?.try_into().ok()?))
}

fn f64_at(buf: &[u8], at: usize) -> Option<f64> {
    Some(f64::from_le_bytes(buf.get(at..at + 8)?.try_into().ok()?))
}

/// An `XLWideString` at `at`: a 4-byte character count and UTF-16LE text.
/// Returns the text and the offset just past it.
fn wide_str(buf: &[u8], at: usize) -> Option<(String, usize)> {
    let count = u32_at(buf, at)? as usize;
    let start = at + 4;
    let end = start.checked_add(count.checked_mul(2)?)?;
    Some((utf16(buf.get(start..end)?), end))
}

fn malformed(what: &str) -> String {
    format!("xlsb: malformed {what} record")
}

// ── Workbook, shared strings, styles ────────────────────────────────────────

struct SheetBundle {
    name: String,
    /// `ST_SheetState`: 0 visible, 1 hidden, 2 very hidden.
    state: u32,
    rel_id: Option<String>,
}

#[derive(Default)]
struct Workbook {
    date1904: bool,
    sheets: Vec<SheetBundle>,
    /// Sheet qualifier (`Name` or `First:Last`, quoted as needed) for each
    /// `BrtExternSheet` entry, or `None` for one that names no local sheet.
    extern_sheets: Vec<Option<String>>,
    /// Defined names in record order: `PtgName` indexes this list (1-based).
    names: Vec<String>,
}

/// A `BrtBundleSh` record: state(4) tab id(4) relationship id, name.
/// Excel 2007 Beta 2 wrote four more bytes before the relationship id
/// (Apache POI's `Simple.xlsb`), so a record that does not parse as
/// specified is read that way.
fn bundle_sheet(body: &[u8]) -> Option<SheetBundle> {
    let at = |rel_at: usize| {
        let (rel_id, name_at) = if u32_at(body, rel_at)? == u32::MAX {
            (None, rel_at + 4)
        } else {
            let (rel, end) = wide_str(body, rel_at)?;
            (Some(rel), end)
        };
        let (name, end) = wide_str(body, name_at)?;
        Some((
            SheetBundle {
                name,
                state: u32_at(body, 0)?,
                rel_id,
            },
            end,
        ))
    };
    // The specified layout fills the record; the Beta 2 one read that way
    // leaves bytes over or runs out of them.
    match at(8) {
        Some((bundle, end)) if end == body.len() => Some(bundle),
        spec => match at(12) {
            Some((bundle, end)) if end == body.len() => Some(bundle),
            _ => spec.map(|(bundle, _)| bundle),
        },
    }
}

fn parse_workbook(bytes: &[u8]) -> Result<Workbook, String> {
    let mut workbook = Workbook::default();
    // `(iSupBook, itabFirst, itabLast)` per XTI, resolved once the sheet
    // list is complete.
    let mut xtis: Vec<(u32, i32, i32)> = Vec::new();
    let mut records = Records::new(bytes);
    while let Some((typ, body)) = records.next_record()? {
        match typ {
            BRT_WB_PROP => workbook.date1904 = body.first().is_some_and(|flags| flags & 1 != 0),
            BRT_BUNDLE_SH => {
                let bundle = bundle_sheet(body).ok_or_else(|| malformed("BrtBundleSh"))?;
                workbook.sheets.push(bundle);
            }
            BRT_EXTERN_SHEET => {
                let count = u32_at(body, 0).ok_or_else(|| malformed("BrtExternSheet"))? as usize;
                xtis = body
                    .get(4..)
                    .unwrap_or_default()
                    .as_chunks::<12>()
                    .0
                    .iter()
                    .take(count)
                    .map(|xti| {
                        (
                            u32::from_le_bytes([xti[0], xti[1], xti[2], xti[3]]),
                            i32::from_le_bytes([xti[4], xti[5], xti[6], xti[7]]),
                            i32::from_le_bytes([xti[8], xti[9], xti[10], xti[11]]),
                        )
                    })
                    .collect();
            }
            BRT_NAME => {
                // flags(4) chKey(1) itab(4) name(XLNameWideString) ...
                let (name, _) = wide_str(body, 9).ok_or_else(|| malformed("BrtName"))?;
                workbook.names.push(name);
            }
            _ => {}
        }
    }
    let sheet_names: Vec<&str> = workbook.sheets.iter().map(|s| s.name.as_str()).collect();
    workbook.extern_sheets = xtis
        .into_iter()
        .map(|(_, first, last)| {
            let name = |index: i32| {
                usize::try_from(index)
                    .ok()
                    .and_then(|i| sheet_names.get(i).copied())
            };
            match (name(first), name(last)) {
                (Some(a), Some(_)) if first == last => Some(ptg::sheet_qualifier(a)),
                (Some(a), Some(b)) => Some(ptg::sheet_span_qualifier(a, b)),
                _ => None,
            }
        })
        .collect();
    Ok(workbook)
}

fn parse_shared_strings(bytes: &[u8]) -> Result<Vec<String>, String> {
    let mut strings = Vec::new();
    let mut records = Records::new(bytes);
    while let Some((typ, body)) = records.next_record()? {
        if typ == BRT_SST_ITEM {
            // RichStr: flags(1) then the text.
            let (text, _) = wide_str(body, 1).ok_or_else(|| malformed("BrtSSTItem"))?;
            strings.push(text);
        }
    }
    Ok(strings)
}

#[derive(Default)]
struct Styles {
    /// The `iFmt` of each cell XF, by XF index.
    xf_formats: Vec<u16>,
    /// The workbook's own number formats, by id.
    custom_formats: HashMap<u32, String>,
}

fn parse_styles(bytes: &[u8]) -> Result<Styles, String> {
    let mut styles = Styles::default();
    let mut in_cell_xfs = false;
    let mut records = Records::new(bytes);
    while let Some((typ, body)) = records.next_record()? {
        match typ {
            BRT_FMT => {
                let id = u16_at(body, 0).ok_or_else(|| malformed("BrtFmt"))?;
                let (code, _) = wide_str(body, 2).ok_or_else(|| malformed("BrtFmt"))?;
                styles.custom_formats.insert(u32::from(id), code);
            }
            BRT_BEGIN_CELL_XFS => in_cell_xfs = true,
            BRT_END_CELL_XFS => in_cell_xfs = false,
            // Cell-style XFs use the same record outside `BrtBeginCellXFs`.
            BRT_XF if in_cell_xfs => {
                styles
                    .xf_formats
                    .push(u16_at(body, 2).ok_or_else(|| malformed("BrtXF"))?);
            }
            _ => {}
        }
    }
    Ok(styles)
}

// ── Worksheet ───────────────────────────────────────────────────────────────

#[derive(Default)]
struct SheetData {
    cells: HashMap<(u32, u32), SheetCell>,
    formulas: HashMap<(u32, u32), String>,
    /// Each cell's XF index, for cells whose XF is not the default.
    styles: HashMap<(u32, u32), u32>,
    merges: Vec<MergeRect>,
}

/// A formula range (`BrtShrFmla` or `BrtArrFmla`), 0-based inclusive.
struct FormulaRange {
    first: (u32, u32),
    last: (u32, u32),
    rgce: Vec<u8>,
    array: bool,
}

fn parse_worksheet(
    bytes: &[u8],
    strings: &[String],
    context: &FormulaContext<'_>,
) -> Result<SheetData, String> {
    let mut data = SheetData::default();
    let mut row = 0u32;
    // Cells whose formula is a lone `PtgExp`: their tokens live in a
    // shared or array formula record that follows the first such cell.
    let mut pending: Vec<(u32, u32)> = Vec::new();
    let mut ranges: Vec<FormulaRange> = Vec::new();
    // Column of the previous cell record in the row, for the short cell
    // records that leave it out.
    let mut last_col: Option<u32> = None;
    let mut widened = Vec::new();
    let mut records = Records::new(bytes);
    while let Some((typ, body)) = records.next_record()? {
        let (typ, body) = widen_short_cell(typ, body, last_col, &mut widened);
        if (BRT_CELL_BLANK..=BRT_FMLA_ERROR).contains(&typ) {
            last_col = u32_at(body, 0);
        }
        match typ {
            BRT_ROW_HDR => {
                last_col = None;
                row = u32_at(body, 0).ok_or_else(|| malformed("BrtRowHdr"))?;
                if row > MAX_ROW {
                    return Err(format!("xlsb: row index {row} is out of range"));
                }
                continue;
            }
            BRT_SHR_FMLA | BRT_ARR_FMLA => {
                let at = if typ == BRT_ARR_FMLA { 17 } else { 16 };
                if let (Some((first, last)), Some(rgce)) = (rfx(body, 0), formula_tokens(body, at))
                {
                    ranges.push(FormulaRange {
                        first,
                        last,
                        rgce: rgce.to_vec(),
                        array: typ == BRT_ARR_FMLA,
                    });
                }
                continue;
            }
            BRT_MERGE_CELL => {
                if let Some(((r1, c1), (r2, c2))) = rfx(body, 0) {
                    data.merges.push(((r1 + 1, c1 + 1), (r2 + 1, c2 + 1)));
                }
                continue;
            }
            _ => {}
        }
        let text = |index: u32| strings.get(index as usize).map(|s| Text::from(s.clone()));
        let Some((value, formula_at)) = cell_value(typ, body, text)? else {
            continue;
        };
        let Some(value) = value else {
            return Err(format!("xlsb: malformed cell record 0x{typ:04X}"));
        };
        let col = u32_at(body, 0).ok_or_else(|| malformed("cell"))?;
        if col > MAX_COL {
            return Err(format!("xlsb: column index {col} is out of range"));
        }
        let key = (row + 1, col + 1);
        let xf = u32_at(body, 4).ok_or_else(|| malformed("cell"))? & 0x00FF_FFFF;
        if xf != 0 {
            data.styles.insert(key, xf);
        }
        if let Some(cell) = value {
            data.cells.insert(key, cell);
        }
        if let Some(rgce) = formula_at.and_then(|at| formula_tokens(body, at)) {
            if rgce.first() == Some(&PTG_EXP) {
                pending.push((row, col));
            } else if let Some(text) = ptg::decode(rgce, (row, col), context) {
                data.formulas.insert(key, text);
            }
        }
    }
    for (row, col) in pending {
        let Some(range) = ranges.iter().find(|range| {
            (range.first.0..=range.last.0).contains(&row)
                && (range.first.1..=range.last.1).contains(&col)
        }) else {
            continue;
        };
        // An array formula is written once, on its top-left cell, as
        // `<f t="array">` is in an .xlsx.
        if range.array && (row, col) != range.first {
            continue;
        }
        if let Some(text) = ptg::decode(&range.rgce, (row, col), context) {
            data.formulas.insert((row + 1, col + 1), text);
        }
    }
    Ok(data)
}

/// `BrtShortBlank`..`BrtShortIsst` (record types 12 to 18, [MS-XLSB] 2.4) are
/// `BrtCellBlank`..`BrtCellIsst` without the column: the cell is the one after
/// the previous cell in the row. SheetJS writes most cells this way.
fn widen_short_cell<'a>(
    typ: u16,
    body: &'a [u8],
    last_col: Option<u32>,
    widened: &'a mut Vec<u8>,
) -> (u16, &'a [u8]) {
    if !(BRT_SHORT_BLANK..=BRT_SHORT_ISST).contains(&typ) {
        return (typ, body);
    }
    let col = last_col.map_or(0, |c| c.saturating_add(1));
    widened.clear();
    widened.extend_from_slice(&col.to_le_bytes());
    widened.extend_from_slice(body);
    (typ - (BRT_SHORT_BLANK - BRT_CELL_BLANK), widened.as_slice())
}

/// A cell record's value (`None` inside for a blank cell) and where its
/// formula starts; `None` for a record that is not a cell. `shared` looks up
/// a shared string.
#[allow(clippy::type_complexity)]
fn cell_value(
    typ: u16,
    body: &[u8],
    shared: impl Fn(u32) -> Option<Text>,
) -> Result<Option<(Option<Option<SheetCell>>, Option<usize>)>, String> {
    Ok(Some(match typ {
        BRT_CELL_RK => (rk_value(body).map(Some), None),
        BRT_CELL_ERROR => (body.get(8).map(|&code| Some(error_cell(code))), None),
        BRT_CELL_BOOL => (body.get(8).map(|&b| Some(SheetCell::Bool(b != 0))), None),
        BRT_CELL_REAL => (f64_at(body, 8).map(|v| Some(num_to_cell(v))), None),
        BRT_CELL_ST => (
            wide_str(body, 8).map(|(s, _)| Some(SheetCell::Str(s.into()))),
            None,
        ),
        BRT_CELL_RSTRING => (
            wide_str(body, 9).map(|(s, _)| Some(SheetCell::Str(s.into()))),
            None,
        ),
        BRT_CELL_ISST => {
            let index = u32_at(body, 8).ok_or_else(|| malformed("BrtCellIsst"))?;
            let text = shared(index)
                .ok_or_else(|| format!("xlsb: shared string index {index} is out of range"))?;
            (Some(Some(SheetCell::Str(text))), None)
        }
        BRT_FMLA_STRING => match wide_str(body, 8) {
            Some((s, end)) => (Some(Some(SheetCell::Str(s.into()))), Some(end + 2)),
            None => (None, None),
        },
        BRT_FMLA_NUM => (f64_at(body, 8).map(|v| Some(num_to_cell(v))), Some(18)),
        BRT_FMLA_BOOL => (
            body.get(8).map(|&b| Some(SheetCell::Bool(b != 0))),
            Some(11),
        ),
        BRT_FMLA_ERROR => (body.get(8).map(|&code| Some(error_cell(code))), Some(11)),
        _ => return Ok(None),
    }))
}

/// An `RfX` range: rwFirst, rwLast, colFirst, colLast as 4-byte values.
fn rfx(body: &[u8], at: usize) -> Option<((u32, u32), (u32, u32))> {
    let (r1, r2) = (u32_at(body, at)?, u32_at(body, at + 4)?);
    let (c1, c2) = (u32_at(body, at + 8)?, u32_at(body, at + 12)?);
    (r1 <= r2 && c1 <= c2 && r2 <= MAX_ROW && c2 <= MAX_COL).then_some(((r1, c1), (r2, c2)))
}

/// The token bytes of a `CellParsedFormula` starting at `at`: `cce` then
/// `rgce`. The trailing extra data (`cb`, `rgcb`) is not needed for text.
fn formula_tokens(body: &[u8], at: usize) -> Option<&[u8]> {
    let cce = u32_at(body, at)? as usize;
    let start = at + 4;
    body.get(start..start.checked_add(cce)?)
}

/// An `RkNumber` ([MS-XLSB] 2.5.122): a 30-bit integer or the high 30 bits
/// of an f64, optionally divided by 100.
fn rk_value(body: &[u8]) -> Option<SheetCell> {
    Some(rk_number(u32_at(body, 8)?))
}

/// An `RkNumber` value (shared with BIFF8 `RK`/`MULRK`).
pub(super) fn rk_number(raw: u32) -> SheetCell {
    let div100 = raw & 1 != 0;
    let value = if raw & 2 != 0 {
        f64::from((raw as i32) >> 2)
    } else {
        f64::from_bits(u64::from(raw & 0xFFFF_FFFC) << 32)
    };
    num_to_cell(if div100 { value / 100.0 } else { value })
}

pub(super) fn error_cell(code: u8) -> SheetCell {
    SheetCell::Error(match code {
        0x00 => ExcelError::Null,
        0x07 => ExcelError::DivZero,
        0x0F => ExcelError::Value,
        0x17 => ExcelError::Ref,
        0x1D => ExcelError::Name,
        0x24 => ExcelError::Num,
        // 0x2A #N/A, 0x2B #GETTING_DATA, and any code this model lacks.
        _ => ExcelError::NA,
    })
}

#[cfg(not(target_family = "wasm"))]
pub(super) mod rows;

#[cfg(test)]
mod damaged_tests;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rk_numbers() {
        let body = |raw: u32| {
            let mut b = vec![0u8; 8];
            b.extend_from_slice(&raw.to_le_bytes());
            b
        };
        assert!(matches!(
            rk_value(&body((7 << 2) | 2)),
            Some(SheetCell::Integer(7))
        ));
        assert!(matches!(
            rk_value(&body((-3i32 << 2) as u32 | 2)),
            Some(SheetCell::Integer(-3))
        ));
        match rk_value(&body((150 << 2) | 3)) {
            Some(SheetCell::Float(v)) => assert_eq!(v, 1.5),
            _ => panic!("expected 1.5"),
        }
        let raw = ((1.25f64.to_bits() >> 32) as u32) & 0xFFFF_FFFC;
        match rk_value(&body(raw)) {
            Some(SheetCell::Float(v)) => assert_eq!(v, 1.25),
            _ => panic!("expected 1.25"),
        }
    }

    #[test]
    fn date1904_comes_from_the_workbook_properties() {
        let path =
            |name: &str| format!("{}/tests/fixtures/xlsb/{name}", env!("CARGO_MANIFEST_DIR"));
        assert!(!date1904_for_path(&path("date.xlsb")).unwrap());
        assert!(date1904_for_path(&path("date_1904.xlsb")).unwrap());
        assert!(crate::reader::xlsx_date1904_for_path(&path("date_1904.xlsb")).unwrap());
    }

    #[test]
    fn a_beta_2_bundle_sheet_has_four_more_bytes() {
        let wide = |s: &str| {
            let mut out = (s.len() as u32).to_le_bytes().to_vec();
            out.extend(s.encode_utf16().flat_map(u16::to_le_bytes));
            out
        };
        for extra in [0, 4] {
            let mut body = vec![0u8; 4 + extra];
            body.extend(1u32.to_le_bytes());
            body.extend(wide("rId1"));
            body.extend(wide("Sheet1"));
            let bundle = bundle_sheet(&body).unwrap();
            assert_eq!(bundle.name, "Sheet1", "extra {extra}");
            assert_eq!(bundle.rel_id.as_deref(), Some("rId1"));
            for cut in 0..body.len() {
                let _ = bundle_sheet(&body[..cut]);
            }
        }
    }

    #[test]
    fn truncated_record_header_is_an_error() {
        // Type 0x09, length 5, but only two body bytes.
        let mut records = Records::new(&[0x09, 0x05, 1, 2]);
        assert!(records.next_record().is_err());
    }
}
