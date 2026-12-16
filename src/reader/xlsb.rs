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

use std::collections::HashMap;
use std::io::{Read, Seek};

use elixcee_types::ExcelError;
use zip::ZipArchive;

use super::biff_ftab::FTAB;
use super::{
    BudgetedRead, MergeRect, ReadBudget, ReadOptions, SheetCell, WorkbookSheet, num_to_cell,
    resolve_number_format, resolve_xlsx_target, validate_shared_strings_within,
    validate_sheet_model_within, validate_workbook_model_count, validate_zip_archive_with_budget,
    xlsx_worksheet_rels, zip_entry_by_part_name, zip_part_name, zip_read_text_with_budget,
};

// Record types ([MS-XLSB] 2.3.2) this reader acts on.
const BRT_ROW_HDR: u16 = 0x0000;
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
pub(super) fn read_xlsb(path: &str, options: &ReadOptions) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    budget.check()?;
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("{path}: {e}"))?;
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
        sheets: &workbook.extern_sheets,
        names: &workbook.names,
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
    Ok(sheets)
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

fn utf16(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| u16::from_le_bytes(*pair))
        .collect();
    String::from_utf16_lossy(&units)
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
    sheets: Vec<SheetBundle>,
    /// Sheet qualifier (`Name` or `First:Last`, quoted as needed) for each
    /// `BrtExternSheet` entry, or `None` for one that names no local sheet.
    extern_sheets: Vec<Option<String>>,
    /// Defined names in record order: `PtgName` indexes this list (1-based).
    names: Vec<String>,
}

fn parse_workbook(bytes: &[u8]) -> Result<Workbook, String> {
    let mut workbook = Workbook::default();
    // `(iSupBook, itabFirst, itabLast)` per XTI, resolved once the sheet
    // list is complete.
    let mut xtis: Vec<(u32, i32, i32)> = Vec::new();
    let mut records = Records::new(bytes);
    while let Some((typ, body)) = records.next_record()? {
        match typ {
            BRT_BUNDLE_SH => {
                let state = u32_at(body, 0).ok_or_else(|| malformed("BrtBundleSh"))?;
                let rel_len = u32_at(body, 8).ok_or_else(|| malformed("BrtBundleSh"))?;
                let (rel_id, name_at) = if rel_len == u32::MAX {
                    (None, 12)
                } else {
                    let (rel, end) = wide_str(body, 8).ok_or_else(|| malformed("BrtBundleSh"))?;
                    (Some(rel), end)
                };
                let (name, _) = wide_str(body, name_at).ok_or_else(|| malformed("BrtBundleSh"))?;
                workbook.sheets.push(SheetBundle {
                    name,
                    state,
                    rel_id,
                });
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
                (Some(a), Some(_)) if first == last => Some(sheet_qualifier(a)),
                (Some(a), Some(b)) => Some(sheet_span_qualifier(a, b)),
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
    let mut records = Records::new(bytes);
    while let Some((typ, body)) = records.next_record()? {
        let (value, formula_at) = match typ {
            BRT_ROW_HDR => {
                row = u32_at(body, 0).ok_or_else(|| malformed("BrtRowHdr"))?;
                if row > MAX_ROW {
                    return Err(format!("xlsb: row index {row} is out of range"));
                }
                continue;
            }
            BRT_CELL_RK => (rk_value(body).map(Some), None),
            BRT_CELL_ERROR => (body.get(8).map(|&code| Some(error_cell(code))), None),
            BRT_CELL_BOOL => (body.get(8).map(|&b| Some(SheetCell::Bool(b != 0))), None),
            BRT_CELL_REAL => (f64_at(body, 8).map(|v| Some(num_to_cell(v))), None),
            BRT_CELL_ST => (
                wide_str(body, 8).map(|(s, _)| Some(SheetCell::Str(s))),
                None,
            ),
            BRT_CELL_RSTRING => (
                wide_str(body, 9).map(|(s, _)| Some(SheetCell::Str(s))),
                None,
            ),
            BRT_CELL_ISST => {
                let index = u32_at(body, 8).ok_or_else(|| malformed("BrtCellIsst"))?;
                let text = strings
                    .get(index as usize)
                    .ok_or_else(|| format!("xlsb: shared string index {index} is out of range"))?;
                (Some(Some(SheetCell::Str(text.clone()))), None)
            }
            BRT_FMLA_STRING => match wide_str(body, 8) {
                Some((s, end)) => (Some(Some(SheetCell::Str(s))), Some(end + 2)),
                None => (None, None),
            },
            BRT_FMLA_NUM => (f64_at(body, 8).map(|v| Some(num_to_cell(v))), Some(18)),
            BRT_FMLA_BOOL => (
                body.get(8).map(|&b| Some(SheetCell::Bool(b != 0))),
                Some(11),
            ),
            BRT_FMLA_ERROR => (body.get(8).map(|&code| Some(error_cell(code))), Some(11)),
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
            _ => continue,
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
            } else if let Some(text) = decode_formula(rgce, (row, col), context) {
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
        if let Some(text) = decode_formula(&range.rgce, (row, col), context) {
            data.formulas.insert((row + 1, col + 1), text);
        }
    }
    Ok(data)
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
    let raw = u32_at(body, 8)?;
    let div100 = raw & 1 != 0;
    let value = if raw & 2 != 0 {
        f64::from((raw as i32) >> 2)
    } else {
        f64::from_bits(u64::from(raw & 0xFFFF_FFFC) << 32)
    };
    Some(num_to_cell(if div100 { value / 100.0 } else { value }))
}

fn error_cell(code: u8) -> SheetCell {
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

fn error_text(code: u8) -> Option<&'static str> {
    Some(match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        _ => return None,
    })
}

// ── Formulas ────────────────────────────────────────────────────────────────

const PTG_EXP: u8 = 0x01;

struct FormulaContext<'a> {
    sheets: &'a [Option<String>],
    names: &'a [String],
}

/// Decodes a parsed formula ([MS-XLSB] 2.2.2) to the text Excel writes in
/// an `.xlsx` `<f>` element (no leading `=`). `cell` is the 0-based position
/// the formula is evaluated at, which the relative `PtgRefN`/`PtgAreaN`
/// tokens of shared formulas are offsets from.
///
/// Returns `None` for a token this decoder does not know or a malformed
/// stream: the cell then keeps its cached value without a formula, rather
/// than getting formula text that means something else.
fn decode_formula(rgce: &[u8], cell: (u32, u32), context: &FormulaContext<'_>) -> Option<String> {
    let mut stack: Vec<String> = Vec::new();
    let mut at = 0usize;
    while at < rgce.len() {
        let ptg = rgce[at];
        at += 1;
        // Reference and value tokens come in reference, value and array
        // classes (0x2X, 0x4X, 0x6X); the text is the same for each.
        let base = if ptg >= 0x20 {
            (ptg & 0x1F) | 0x20
        } else {
            ptg
        };
        match base {
            0x03..=0x11 => {
                let right = stack.pop()?;
                let left = stack.pop()?;
                let op = [
                    "+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":",
                ][usize::from(ptg - 0x03)];
                stack.push(format!("{left}{op}{right}"));
            }
            0x12 => {
                let operand = stack.pop()?;
                stack.push(format!("+{operand}"));
            }
            0x13 => {
                let operand = stack.pop()?;
                stack.push(format!("-{operand}"));
            }
            0x14 => {
                let operand = stack.pop()?;
                stack.push(format!("{operand}%"));
            }
            0x15 => {
                let operand = stack.pop()?;
                stack.push(format!("({operand})"));
            }
            0x16 => stack.push(String::new()),
            0x17 => {
                let count = usize::from(u16_at(rgce, at)?);
                let end = at + 2 + count * 2;
                let text = utf16(rgce.get(at + 2..end)?);
                stack.push(format!("\"{}\"", text.replace('"', "\"\"")));
                at = end;
            }
            0x18 => return None, // PtgExtend (structured references, …)
            0x19 => {
                let kind = *rgce.get(at)?;
                at += 1;
                match kind {
                    // PtgAttrChoose: a jump table of (count + 1) offsets.
                    0x04 => {
                        let count = usize::from(u16_at(rgce, at)?);
                        at += 2 + (count + 1) * 2;
                    }
                    // PtgAttrSum: SUM with a single argument.
                    0x10 => {
                        let operand = stack.pop()?;
                        stack.push(format!("SUM({operand})"));
                        at += 2;
                    }
                    // Semi(volatile), If, Goto, Baxcel, Space, SpaceSemi:
                    // no effect on the text.
                    0x01 | 0x02 | 0x08 | 0x20 | 0x21 | 0x40 | 0x41 => at += 2,
                    _ => return None,
                }
                if at > rgce.len() {
                    return None;
                }
            }
            0x1C => {
                stack.push(error_text(*rgce.get(at)?)?.to_string());
                at += 1;
            }
            0x1D => {
                let value = *rgce.get(at)?;
                stack.push(if value != 0 { "TRUE" } else { "FALSE" }.to_string());
                at += 1;
            }
            0x1E => {
                stack.push(u16_at(rgce, at)?.to_string());
                at += 2;
            }
            0x1F => {
                stack.push(format_number(f64_at(rgce, at)?));
                at += 8;
            }
            // PtgArray: the constant values sit in the extra data after the
            // tokens, which is not decoded here.
            0x20 => return None,
            0x21 => {
                let index = usize::from(u16_at(rgce, at)?);
                at += 2;
                let (name, argc) = *FTAB.get(index)?;
                if argc >= 128 {
                    return None;
                }
                push_call(&mut stack, name, usize::from(argc))?;
            }
            0x22 => {
                let argc = usize::from(*rgce.get(at)?);
                let index = usize::from(u16_at(rgce, at + 1)? & 0x7FFF);
                at += 3;
                if index == 255 {
                    // A user-defined or newer function: its name is the
                    // first operand (a `PtgName` such as `_xlfn.XLOOKUP`).
                    if argc == 0 || stack.len() < argc {
                        return None;
                    }
                    let args = stack.split_off(stack.len() - (argc - 1));
                    let name = stack.pop()?;
                    if name.is_empty() {
                        return None;
                    }
                    stack.push(format!("{name}({})", args.join(",")));
                } else {
                    let (name, _) = *FTAB.get(index)?;
                    push_call(&mut stack, name, argc)?;
                }
            }
            0x23 => {
                let index = u32_at(rgce, at)? as usize;
                at += 4;
                stack.push(context.names.get(index.checked_sub(1)?)?.clone());
            }
            0x24 | 0x2C => {
                let (row, col) = (u32_at(rgce, at)?, u16_at(rgce, at + 4)?);
                at += 6;
                stack.push(cell_ref(row, col, cell, base == 0x2C)?);
            }
            0x25 | 0x2D => {
                let (r1, r2) = (u32_at(rgce, at)?, u32_at(rgce, at + 4)?);
                let (c1, c2) = (u16_at(rgce, at + 8)?, u16_at(rgce, at + 10)?);
                at += 12;
                stack.push(area_ref(r1, r2, c1, c2, cell, base == 0x2D)?);
            }
            // PtgMemArea, PtgMemErr, PtgMemNoMem: 4 unused bytes and the
            // length of the reference subexpression that follows, which is
            // decoded as ordinary tokens.
            0x26..=0x28 => at += 6,
            // PtgMemFunc: the same without the unused bytes.
            0x29 => at += 2,
            0x2A => {
                at += 6;
                stack.push("#REF!".to_string());
            }
            0x2B => {
                at += 12;
                stack.push("#REF!".to_string());
            }
            0x3A => {
                let sheet = extern_sheet(context, u16_at(rgce, at)?)?;
                let (row, col) = (u32_at(rgce, at + 2)?, u16_at(rgce, at + 6)?);
                at += 8;
                stack.push(format!("{sheet}!{}", cell_ref(row, col, cell, false)?));
            }
            0x3B => {
                let sheet = extern_sheet(context, u16_at(rgce, at)?)?;
                let (r1, r2) = (u32_at(rgce, at + 2)?, u32_at(rgce, at + 6)?);
                let (c1, c2) = (u16_at(rgce, at + 10)?, u16_at(rgce, at + 12)?);
                at += 14;
                stack.push(format!(
                    "{sheet}!{}",
                    area_ref(r1, r2, c1, c2, cell, false)?
                ));
            }
            0x3C => {
                let sheet = extern_sheet(context, u16_at(rgce, at)?)?;
                at += 8;
                stack.push(format!("{sheet}!#REF!"));
            }
            0x3D => {
                let sheet = extern_sheet(context, u16_at(rgce, at)?)?;
                at += 14;
                stack.push(format!("{sheet}!#REF!"));
            }
            // PtgExp outside a lone-token formula, PtgTbl (data tables),
            // PtgNameX (external names) and anything unknown.
            _ => return None,
        }
        if at > rgce.len() {
            return None;
        }
    }
    if stack.len() == 1 { stack.pop() } else { None }
}

fn push_call(stack: &mut Vec<String>, name: &str, argc: usize) -> Option<()> {
    if stack.len() < argc {
        return None;
    }
    let args = stack.split_off(stack.len() - argc);
    stack.push(format!("{name}({})", args.join(",")));
    Some(())
}

fn extern_sheet<'a>(context: &FormulaContext<'a>, ixti: u16) -> Option<&'a str> {
    context.sheets.get(usize::from(ixti))?.as_deref()
}

const ROW_RELATIVE: u16 = 0x8000;
const COL_RELATIVE: u16 = 0x4000;
const COL_MASK: u16 = 0x3FFF;

/// Resolves one corner of a reference to a 0-based `(row, col)` plus its
/// relative flags. In the `N` forms (shared formulas) a relative row is a
/// signed offset and a relative column a signed 14-bit offset from `cell`.
fn resolve_corner(
    row: u32,
    col: u16,
    cell: (u32, u32),
    offsets: bool,
) -> Option<(u32, u32, bool, bool)> {
    let row_rel = col & ROW_RELATIVE != 0;
    let col_rel = col & COL_RELATIVE != 0;
    let mut r = row;
    let mut c = u32::from(col & COL_MASK);
    if offsets {
        if row_rel {
            r = (i64::from(cell.0) + i64::from(row as i32)).rem_euclid(i64::from(MAX_ROW) + 1)
                as u32;
        }
        if col_rel {
            let delta = i64::from(((col << 2) as i16) >> 2);
            c = (i64::from(cell.1) + delta).rem_euclid(i64::from(MAX_COL) + 1) as u32;
        }
    }
    (r <= MAX_ROW && c <= MAX_COL).then_some((r, c, row_rel, col_rel))
}

fn cell_ref(row: u32, col: u16, cell: (u32, u32), offsets: bool) -> Option<String> {
    let (r, c, row_rel, col_rel) = resolve_corner(row, col, cell, offsets)?;
    Some(format!(
        "{}{}{}{}",
        if col_rel { "" } else { "$" },
        super::col_letters(c + 1),
        if row_rel { "" } else { "$" },
        r + 1
    ))
}

/// An area, written as whole columns (`A:C`) or whole rows (`1:3`) when it
/// spans the full height or width of the sheet, as Excel writes it.
fn area_ref(r1: u32, r2: u32, c1: u16, c2: u16, cell: (u32, u32), offsets: bool) -> Option<String> {
    let first = resolve_corner(r1, c1, cell, offsets)?;
    let last = resolve_corner(r2, c2, cell, offsets)?;
    let col = |c: u32, rel: bool| {
        format!(
            "{}{}",
            if rel { "" } else { "$" },
            super::col_letters(c + 1)
        )
    };
    let row = |r: u32, rel: bool| format!("{}{}", if rel { "" } else { "$" }, r + 1);
    if first.0 == 0 && last.0 == MAX_ROW {
        return Some(format!("{}:{}", col(first.1, first.3), col(last.1, last.3)));
    }
    if first.1 == 0 && last.1 == MAX_COL {
        return Some(format!("{}:{}", row(first.0, first.2), row(last.0, last.2)));
    }
    Some(format!(
        "{}{}:{}{}",
        col(first.1, first.3),
        row(first.0, first.2),
        col(last.1, last.3),
        row(last.0, last.2)
    ))
}

/// A number constant as Excel writes it in formula text.
fn format_number(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        let text = format!("{value}");
        if text.contains('e') {
            format!("{value:E}")
        } else {
            text
        }
    }
}

/// `Name`, quoted with `'…'` when a formula needs it.
fn sheet_qualifier(name: &str) -> String {
    if needs_quoting(name) {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_string()
    }
}

fn sheet_span_qualifier(first: &str, last: &str) -> String {
    if needs_quoting(first) || needs_quoting(last) {
        format!(
            "'{}:{}'",
            first.replace('\'', "''"),
            last.replace('\'', "''")
        )
    } else {
        format!("{first}:{last}")
    }
}

fn needs_quoting(name: &str) -> bool {
    let mut chars = name.chars();
    match chars.next() {
        Some(c) if c.is_alphabetic() || c == '_' => {}
        _ => return true,
    }
    if !chars.all(|c| c.is_alphanumeric() || c == '_' || c == '.') {
        return true;
    }
    // A name that reads as a cell reference (`A1`, `XFD100`) or an R1C1
    // reference (`R1C1`, `R`, `C`) must be quoted.
    let upper = name.to_ascii_uppercase();
    let letters = upper.chars().take_while(char::is_ascii_alphabetic).count();
    let digits = &upper[letters..];
    if (1..=3).contains(&letters)
        && !digits.is_empty()
        && digits.chars().all(|c| c.is_ascii_digit())
    {
        return true;
    }
    upper == "R"
        || upper == "C"
        || upper.starts_with('R') && upper[1..].chars().all(|c| c.is_ascii_digit() || c == 'C')
}

#[cfg(test)]
mod damaged_tests;

#[cfg(test)]
mod tests {
    use super::*;

    fn context<'a>(sheets: &'a [Option<String>], names: &'a [String]) -> FormulaContext<'a> {
        FormulaContext { sheets, names }
    }

    fn ref_token(ptg: u8, row: u32, col: u16) -> Vec<u8> {
        let mut t = vec![ptg];
        t.extend_from_slice(&row.to_le_bytes());
        t.extend_from_slice(&col.to_le_bytes());
        t
    }

    #[test]
    fn decodes_operators_functions_and_references() {
        // SUM(A1:B2)*2 & "x""y"
        let mut rgce = vec![0x25];
        rgce.extend_from_slice(&0u32.to_le_bytes());
        rgce.extend_from_slice(&1u32.to_le_bytes());
        rgce.extend_from_slice(&(0xC000u16).to_le_bytes());
        rgce.extend_from_slice(&(0xC001u16).to_le_bytes());
        rgce.extend_from_slice(&[0x19, 0x10, 0, 0]); // AttrSum
        rgce.extend_from_slice(&[0x1E, 2, 0, 0x05]); // 2, *
        rgce.extend_from_slice(&[0x17, 3, 0]);
        for unit in "x\"y".encode_utf16() {
            rgce.extend_from_slice(&unit.to_le_bytes());
        }
        rgce.push(0x08); // &
        assert_eq!(
            decode_formula(&rgce, (0, 0), &context(&[], &[])).as_deref(),
            Some("SUM(A1:B2)*2&\"x\"\"y\"")
        );
    }

    #[test]
    fn decodes_shared_formula_offsets_and_absolute_refs() {
        // RefN one row up, same column, evaluated at C6.
        let rgce = ref_token(0x4C, (-1i32) as u32, 0xC000);
        assert_eq!(
            decode_formula(&rgce, (5, 2), &context(&[], &[])).as_deref(),
            Some("C5")
        );
        let rgce = ref_token(0x44, 1, 2);
        assert_eq!(
            decode_formula(&rgce, (0, 0), &context(&[], &[])).as_deref(),
            Some("$C$2")
        );
    }

    #[test]
    fn writes_whole_columns_and_quoted_sheets() {
        let sheets = [Some(sheet_qualifier("My Data"))];
        let mut rgce = vec![0x3B, 0, 0];
        rgce.extend_from_slice(&0u32.to_le_bytes());
        rgce.extend_from_slice(&MAX_ROW.to_le_bytes());
        rgce.extend_from_slice(&0u16.to_le_bytes());
        rgce.extend_from_slice(&2u16.to_le_bytes());
        assert_eq!(
            decode_formula(&rgce, (0, 0), &context(&sheets, &[])).as_deref(),
            Some("'My Data'!$A:$C")
        );
    }

    #[test]
    fn user_defined_function_takes_its_name_from_the_first_operand() {
        let names = ["_xlfn.XLOOKUP".to_string()];
        let mut rgce = vec![0x23, 1, 0, 0, 0];
        rgce.extend_from_slice(&ref_token(0x44, 0, 0xC000));
        rgce.extend_from_slice(&[0x22, 2, 0xFF, 0x00]);
        assert_eq!(
            decode_formula(&rgce, (0, 0), &context(&[], &names)).as_deref(),
            Some("_xlfn.XLOOKUP(A1)")
        );
    }

    #[test]
    fn unknown_or_truncated_tokens_give_no_formula() {
        let ctx = context(&[], &[]);
        assert_eq!(decode_formula(&[0x20, 0, 0], (0, 0), &ctx), None); // PtgArray
        assert_eq!(decode_formula(&[0x44, 0, 0], (0, 0), &ctx), None);
        assert_eq!(decode_formula(&[0x03], (0, 0), &ctx), None);
        assert_eq!(
            decode_formula(&[0x1E, 1, 0, 0x1E, 2, 0], (0, 0), &ctx),
            None
        );
    }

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
    fn sheet_names_that_need_quotes() {
        for name in ["My Data", "A1", "xfd100", "R1C1", "1st", "a-b", "R"] {
            assert!(needs_quoting(name), "{name}");
        }
        for name in ["Sheet1", "Data", "売上", "_x", "ABCD1"] {
            assert!(!needs_quoting(name), "{name}");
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
    fn truncated_record_header_is_an_error() {
        // Type 0x09, length 5, but only two body bytes.
        let mut records = Records::new(&[0x09, 0x05, 1, 2]);
        assert!(records.next_record().is_err());
    }
}
