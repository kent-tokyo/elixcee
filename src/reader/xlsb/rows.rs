//! The `.xlsb` side of [`crate::reader::rows::RowReader`]: reads the parts
//! needed up front, cuts the worksheet stream into rows on the worker thread
//! and decodes each row on the caller's.

use crate::reader::XlsxStyles;
use std::io::{BufRead, Read, Seek};

use elixcee_types::Text;

use super::*;
use crate::reader::rows::{CellMeta, SharedStrings, SheetRow, check_columns};

/// `BrtEndSheetData`: no cell records follow it.
const BRT_END_SHEET_DATA: u16 = 0x0092;

/// What an `.xlsb` package holds besides the cells of the chosen sheet.
pub(crate) struct Package {
    /// `(name, part target)` of every worksheet, in workbook order.
    pub(crate) sheets: Vec<(String, String)>,
    pub(crate) date1904: bool,
}

/// The worksheets of the package in `archive`.
pub(crate) fn package<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    budget: &ReadBudget,
) -> Result<Package, String> {
    let rels_xml = zip_read_text_with_budget(archive, "xl/_rels/workbook.bin.rels", budget)?;
    let rels = xlsx_worksheet_rels(&rels_xml)?;
    let workbook = parse_workbook(&read_part(archive, "xl/workbook.bin", budget)?)?;
    validate_workbook_model_count(workbook.sheets.len())?;
    let sheets = workbook
        .sheets
        .into_iter()
        .filter_map(|bundle| {
            let target = rels.get(bundle.rel_id.as_deref()?)?.clone();
            Some((bundle.name, target))
        })
        .collect();
    Ok(Package {
        sheets,
        date1904: workbook.date1904,
    })
}

pub(crate) fn shared_strings<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    budget: &ReadBudget,
) -> Result<SharedStrings, String> {
    let strings = match read_optional_part(archive, "xl/sharedStrings.bin", budget)? {
        Some(bytes) => parse_shared_strings(&bytes)?,
        None => Vec::new(),
    };
    validate_shared_strings_within(&strings, &budget.limits)?;
    Ok(SharedStrings::from_entries(strings))
}

pub(crate) fn styles<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    budget: &ReadBudget,
) -> Result<XlsxStyles, String> {
    let Some(bytes) = read_optional_part(archive, "xl/styles.bin", budget)? else {
        return Ok(XlsxStyles::default());
    };
    let styles = parse_styles(&bytes)?;
    Ok(XlsxStyles {
        cell_xfs: styles
            .xf_formats
            .into_iter()
            .map(|id| Some(u32::from(id)))
            .collect(),
        number_formats: styles.custom_formats,
        ..XlsxStyles::default()
    })
}

/// Cuts a worksheet part into rows without holding more than one of them.
/// A row is written to the buffer as its records, each `type: u16`,
/// `length: u32` and body; the first is its `BrtRowHdr`.
pub(crate) struct Framer<R: BufRead> {
    input: R,
    max_row_bytes: usize,
    /// The row header that ended the previous row.
    next_header: Option<Vec<u8>>,
    done: bool,
}

impl<R: BufRead> Framer<R> {
    pub(crate) fn new(input: R, max_row_bytes: usize) -> Self {
        Self {
            input,
            max_row_bytes,
            next_header: None,
            done: false,
        }
    }

    fn byte(&mut self) -> Result<Option<u8>, String> {
        let buf = self.input.fill_buf().map_err(|e| e.to_string())?;
        let Some(&b) = buf.first() else {
            return Ok(None);
        };
        self.input.consume(1);
        Ok(Some(b))
    }

    /// The next record's type and body length, or `None` at the end.
    fn header(&mut self) -> Result<Option<(u16, usize)>, String> {
        let truncated = || "xlsb: record header is truncated".to_string();
        let Some(first) = self.byte()? else {
            return Ok(None);
        };
        let typ = if first & 0x80 != 0 {
            let high = self.byte()?.ok_or_else(truncated)?;
            u16::from(first & 0x7F) | (u16::from(high & 0x7F) << 7)
        } else {
            u16::from(first)
        };
        let mut len = 0usize;
        for i in 0..4 {
            let b = self.byte()?.ok_or_else(truncated)?;
            len |= usize::from(b & 0x7F) << (7 * i);
            if b & 0x80 == 0 {
                break;
            }
        }
        Ok(Some((typ, len)))
    }

    fn body(&mut self, typ: u16, len: usize, buf: &mut Vec<u8>) -> Result<(), String> {
        let read = (&mut self.input)
            .take(len as u64)
            .read_to_end(buf)
            .map_err(|e| e.to_string())?;
        if read != len {
            return Err(format!(
                "xlsb: record 0x{typ:04X} runs past the end of its part"
            ));
        }
        Ok(())
    }

    fn check_size(&self, bytes: usize) -> Result<(), String> {
        if bytes > self.max_row_bytes {
            return Err(format!(
                "worksheet row exceeds max_row_bytes ({})",
                self.max_row_bytes
            ));
        }
        Ok(())
    }

    /// Append the next row to `buf`; `false` when there is none.
    pub(crate) fn next_row_into(&mut self, buf: &mut Vec<u8>) -> Result<bool, String> {
        let start = buf.len();
        let mut in_row = false;
        if let Some(header) = self.next_header.take() {
            push_record(buf, BRT_ROW_HDR, &header);
            in_row = true;
        }
        while !self.done {
            let Some((typ, len)) = self.header()? else {
                break;
            };
            let short = (BRT_SHORT_BLANK..=BRT_SHORT_ISST).contains(&typ);
            let cell = (BRT_CELL_BLANK..=BRT_FMLA_ERROR).contains(&typ) || short;
            if typ == BRT_ROW_HDR {
                self.check_size(len)?;
                let mut header = Vec::new();
                self.body(typ, len, &mut header)?;
                if in_row {
                    self.next_header = Some(header);
                    return Ok(true);
                }
                push_record(buf, typ, &header);
                in_row = true;
            } else if cell && in_row {
                self.check_size((buf.len() - start).saturating_add(len))?;
                buf.extend_from_slice(&typ.to_le_bytes());
                buf.extend_from_slice(&(len as u32).to_le_bytes());
                self.body(typ, len, buf)?;
            } else {
                let skipped = std::io::copy(
                    &mut (&mut self.input).take(len as u64),
                    &mut std::io::sink(),
                )
                .map_err(|e| e.to_string())?;
                if skipped != len as u64 {
                    return Err(format!(
                        "xlsb: record 0x{typ:04X} runs past the end of its part"
                    ));
                }
                if typ == BRT_END_SHEET_DATA {
                    self.done = true;
                }
            }
        }
        Ok(in_row)
    }
}

fn push_record(buf: &mut Vec<u8>, typ: u16, body: &[u8]) {
    buf.extend_from_slice(&typ.to_le_bytes());
    buf.extend_from_slice(&(body.len() as u32).to_le_bytes());
    buf.extend_from_slice(body);
}

/// Decode one row cut by [`Framer`]. `meta` receives each cell's metadata.
pub(crate) fn decode_row(
    mut row: &[u8],
    shared: &SharedStrings,
    max_columns: usize,
    formulas: bool,
    meta: &mut Vec<CellMeta>,
) -> Result<SheetRow, String> {
    let mut number = 0u32;
    let mut cells: Vec<Option<SheetCell>> = Vec::new();
    let mut last_col: Option<u32> = None;
    let mut widened = Vec::new();
    while row.len() >= 6 {
        let typ = u16::from_le_bytes([row[0], row[1]]);
        let len = u32::from_le_bytes([row[2], row[3], row[4], row[5]]) as usize;
        let body = &row[6..6 + len];
        row = &row[6 + len..];
        if typ == BRT_ROW_HDR {
            let index = u32_at(body, 0).ok_or_else(|| malformed("BrtRowHdr"))?;
            if index > MAX_ROW {
                return Err(format!("xlsb: row index {index} is out of range"));
            }
            number = index + 1;
            continue;
        }
        let (typ, body) = widen_short_cell(typ, body, last_col, &mut widened);
        last_col = u32_at(body, 0);
        let text = |index: u32| {
            ((index as usize) < shared.len()).then(|| Text::from(shared.get(index as usize)))
        };
        let Some((value, formula_at)) = cell_value(typ, body, text)? else {
            continue;
        };
        let Some(value) = value else {
            return Err(format!("xlsb: malformed cell record 0x{typ:04X}"));
        };
        let Some(value) = value else { continue };
        let col = u32_at(body, 0).ok_or_else(|| malformed("cell"))?;
        if col > MAX_COL {
            return Err(format!("xlsb: column index {col} is out of range"));
        }
        check_columns(col + 1, max_columns)?;
        let slot = col as usize;
        if cells.len() <= slot {
            cells.resize(slot + 1, None);
            meta.resize(slot + 1, CellMeta::default());
        }
        let style = u32_at(body, 4).ok_or_else(|| malformed("cell"))? & 0x00FF_FFFF;
        let formula = formulas && formula_at.is_some();
        meta[slot] = CellMeta {
            style,
            error: matches!(value, SheetCell::Error(_)),
            formula,
            formula_cached: formula,
            ..CellMeta::default()
        };
        cells[slot] = Some(value);
    }
    Ok(SheetRow { row: number, cells })
}
