//! Native reader for Excel 97-2003 workbooks (`.xls`, [MS-XLS] BIFF8) and
//! Excel 5.0/95 workbooks (BIFF5).
//!
//! An `.xls` file is an OLE compound file (`cfb.rs`) whose `Workbook` (or,
//! for BIFF5, `Book`) stream is a sequence of records: workbook globals
//! (shared strings, number formats, sheet list, names), then one substream
//! per sheet. This module reads cell values, formula text (BIFF8; decoded
//! from the parsed-token form, shared formulas included), each cell's number
//! format, sheet visibility, merged ranges and the 1904 date system. Styles
//! beyond the number format, comments and other objects are not imported;
//! saving always writes `.xlsx`/`.xlsm`/`.ods`.
//!
//! It replaced calamine, so `.xls` needs no optional feature. Text of a
//! BIFF5 workbook in a code page other than Windows-1252 is decoded with
//! `encoding_rs` under the `legacy-formats` feature.

use std::collections::HashMap;

use super::cfb::CompoundFile;
use super::ptg::{self, Dialect, FormulaContext, PTG_EXP, utf16};
use super::source::Source;
use super::xlsb::{error_cell, rk_number};
use super::{
    MergeRect, ReadBudget, ReadOptions, SheetCell, WorkbookSheet, foreign, num_to_cell,
    resolve_number_format, validate_shared_strings_within, validate_sheet_model_within,
    validate_workbook_model_count,
};

// Record types ([MS-XLS] 2.3) this reader acts on.
const FORMULA: u16 = 0x0006;
const EOF: u16 = 0x000A;
const EXTERNSHEET: u16 = 0x0017;
const NAME: u16 = 0x0018;
const DATEMODE: u16 = 0x0022;
const EXTERNNAME: u16 = 0x0023;
const FILEPASS: u16 = 0x002F;
const CONTINUE: u16 = 0x003C;
const CODEPAGE: u16 = 0x0042;
const BOUNDSHEET: u16 = 0x0085;
const MULRK: u16 = 0x00BD;
const DIMENSIONS: u16 = 0x0200;
const RSTRING: u16 = 0x00D6;
const XF: u16 = 0x00E0;
const MERGECELLS: u16 = 0x00E5;
const SST: u16 = 0x00FC;
const LABELSST: u16 = 0x00FD;
const SUPBOOK: u16 = 0x01AE;
const NUMBER: u16 = 0x0203;
const LABEL: u16 = 0x0204;
const BOOLERR: u16 = 0x0205;
const STRING: u16 = 0x0207;
const ARRAY: u16 = 0x0221;
const RK: u16 = 0x027E;
const FORMAT: u16 = 0x041E;
const SHRFMLA: u16 = 0x04BC;
const BOF: u16 = 0x0809;

/// Reads every worksheet of the `.xls` workbook at `path`.
/// Returns the sheets and whether the workbook uses the 1904 date system.
/// `code_page` replaces the one the workbook declares.
pub(super) fn read_xls(
    source: &Source<'_>,
    options: &ReadOptions,
    code_page: Option<u16>,
) -> Result<(Vec<WorkbookSheet>, bool), String> {
    let path = &source.to_string();
    let mut budget = ReadBudget::new(options)?;
    budget.check()?;
    let stream = workbook_stream(source, &mut budget)?;
    let globals = parse_globals(path, &stream, code_page)?;
    validate_workbook_model_count(globals.sheets.len())?;
    validate_shared_strings_within(&globals.strings, &budget.limits)?;

    let context = FormulaContext {
        dialect: if globals.biff8 {
            Dialect::Biff8
        } else {
            Dialect::Biff5
        },
        sheets: &globals.extern_sheets,
        names: &globals.names,
        extern_names: &globals.extern_names,
        biff5_sheets: &globals.sheet_names,
        codepage: globals.codepage,
    };
    let mut sheets = Vec::new();
    for sheet in &globals.sheets {
        // Chart, macro and VBA module sheets have no cells to import.
        if sheet.kind != 0 {
            continue;
        }
        budget.check()?;
        let substream = stream
            .get(sheet.offset as usize..)
            .ok_or_else(|| format!("sheet '{}' starts past the end of the workbook", sheet.name))?;
        let data = parse_sheet(substream, &globals, &context)?;
        validate_sheet_model_within(
            &sheet.name,
            data.cells.len(),
            data.merges.len(),
            &budget.limits,
        )?;
        let cell_number_formats = data
            .styles
            .iter()
            .filter_map(|(&key, &xf)| {
                let code = globals.xf_codes.get(usize::from(xf))?.as_ref()?;
                Some((key, code.clone()))
            })
            .collect();
        sheets.push(WorkbookSheet {
            name: sheet.name.clone(),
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
            sheet_state: match sheet.state {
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
    Ok((sheets, globals.date1904))
}

/// Whether the `.xls` workbook at `path` uses the 1904 date system.
pub(super) fn date1904_for_path(path: &str) -> Result<bool, String> {
    let mut budget = ReadBudget::new(&ReadOptions::default())?;
    let stream = workbook_stream(&Source::path(path), &mut budget)?;
    let mut records = Records::new(&stream);
    while let Some(record) = records.next_record()? {
        match record.typ {
            DATEMODE => return Ok(u16_at(record.data(), 0) == Some(1)),
            EOF => break,
            _ => {}
        }
    }
    Ok(false)
}

/// The workbook's defined names with their formula text, as the VM loads
/// them from an `.xlsx`. `local_sheet_id` counts imported worksheets only.
pub(super) fn defined_names_for_path(path: &str) -> Result<Vec<super::XlsxDefinedName>, String> {
    let mut budget = ReadBudget::new(&ReadOptions::default())?;
    let stream = workbook_stream(&Source::path(path), &mut budget)?;
    let globals = parse_globals(path, &stream, None)?;
    let context = FormulaContext {
        dialect: if globals.biff8 {
            Dialect::Biff8
        } else {
            Dialect::Biff5
        },
        sheets: &globals.extern_sheets,
        names: &globals.names,
        extern_names: &globals.extern_names,
        biff5_sheets: &globals.sheet_names,
        codepage: globals.codepage,
    };
    // BOUNDSHEET index -> index among the worksheets read_xls returns.
    let mut worksheet_index = Vec::new();
    let mut next = 0usize;
    for sheet in &globals.sheets {
        worksheet_index.push((sheet.kind == 0).then(|| {
            next += 1;
            next - 1
        }));
    }
    let mut names = Vec::new();
    for (name, (itab, rgce)) in globals.names.iter().zip(&globals.name_formulas) {
        // `_xlfn.` names are placeholders for functions newer than the file
        // format, not names a user defined.
        if name
            .get(..6)
            .is_some_and(|p| p.eq_ignore_ascii_case("_xlfn."))
        {
            continue;
        }
        let local_sheet_id = match usize::from(*itab) {
            0 => None,
            itab => match worksheet_index.get(itab - 1).copied().flatten() {
                Some(index) => Some(index),
                None => continue,
            },
        };
        let Some(text) = ptg::decode(rgce, (0, 0), &context) else {
            continue;
        };
        names.push(super::XlsxDefinedName {
            name: name.clone(),
            local_sheet_id,
            raw_text: text,
        });
    }
    Ok(names)
}

fn workbook_stream(source: &Source<'_>, budget: &mut ReadBudget) -> Result<Vec<u8>, String> {
    let path = &source.to_string();
    let bytes = source.read().map_err(|e| format!("{path}: {e}"))?;
    let file = CompoundFile::parse(&bytes).map_err(|e| format!("{path}: {e}"))?;
    if file.has("EncryptedPackage") {
        return Err(foreign::encrypted_workbook_error(path));
    }
    let max = budget.limits.max_zip_entry_bytes;
    let stream = match file.stream("Workbook", max)? {
        Some(stream) => stream,
        None => file
            .stream("Book", max)?
            .ok_or_else(|| format!("{path}: the file has no Workbook stream"))?,
    };
    budget.charge(stream.len() as u64, "Workbook")?;
    Ok(stream)
}

// ── Records ─────────────────────────────────────────────────────────────────

/// A record with the bodies of the `CONTINUE` records that follow it.
struct Record<'a> {
    typ: u16,
    body: &'a [u8],
    /// `CONTINUE` bodies; empty (no allocation) for almost every record.
    more: Vec<&'a [u8]>,
}

impl<'a> Record<'a> {
    fn data(&self) -> &'a [u8] {
        self.body
    }

    fn reader(&self, at: usize) -> Reader<'_, 'a> {
        Reader::new(self.body, &self.more, at)
    }
}

struct Records<'a> {
    stream: &'a [u8],
    pos: usize,
}

impl<'a> Records<'a> {
    fn new(stream: &'a [u8]) -> Self {
        Self { stream, pos: 0 }
    }

    fn raw(&mut self) -> Result<Option<(u16, &'a [u8])>, String> {
        if self.pos >= self.stream.len() {
            return Ok(None);
        }
        let (Some(typ), Some(len)) = (
            u16_at(self.stream, self.pos),
            u16_at(self.stream, self.pos + 2),
        ) else {
            // A few writers leave padding after the last EOF.
            return Ok(None);
        };
        let start = self.pos + 4;
        let end = start + usize::from(len);
        let body = self
            .stream
            .get(start..end)
            .ok_or_else(|| format!("xls: record 0x{typ:04X} runs past the end of the stream"))?;
        self.pos = end;
        Ok(Some((typ, body)))
    }

    fn next_record(&mut self) -> Result<Option<Record<'a>>, String> {
        let Some((typ, body)) = self.raw()? else {
            return Ok(None);
        };
        let mut more = Vec::new();
        while u16_at(self.stream, self.pos) == Some(CONTINUE) {
            let Some((_, next)) = self.raw()? else { break };
            more.push(next);
        }
        Ok(Some(Record { typ, body, more }))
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

fn malformed(what: &str) -> String {
    format!("xls: malformed {what} record")
}

/// Reads a record body that may continue into `CONTINUE` records. Character
/// data split across a boundary starts again with a flags byte that says
/// whether the rest is 8- or 16-bit ([MS-XLS] 2.5.293).
struct Reader<'r, 'a> {
    first: &'a [u8],
    more: &'r [&'a [u8]],
    part: usize,
    pos: usize,
}

impl<'r, 'a> Reader<'r, 'a> {
    fn new(first: &'a [u8], more: &'r [&'a [u8]], pos: usize) -> Self {
        Self {
            first,
            more,
            part: 0,
            pos,
        }
    }

    fn part(&self, index: usize) -> Option<&'a [u8]> {
        if index == 0 {
            Some(self.first)
        } else {
            self.more.get(index - 1).copied()
        }
    }

    fn current(&mut self) -> Option<&'a [u8]> {
        while self.pos >= self.part(self.part)?.len() {
            self.part += 1;
            self.pos = 0;
        }
        Some(&self.part(self.part)?[self.pos..])
    }

    fn at_end(&mut self) -> bool {
        self.current().is_none()
    }

    fn u8(&mut self) -> Option<u8> {
        let b = *self.current()?.first()?;
        self.pos += 1;
        Some(b)
    }

    fn u16(&mut self) -> Option<u16> {
        Some(u16::from_le_bytes([self.u8()?, self.u8()?]))
    }

    fn u32(&mut self) -> Option<u32> {
        Some(u32::from_le_bytes([
            self.u8()?,
            self.u8()?,
            self.u8()?,
            self.u8()?,
        ]))
    }

    fn skip(&mut self, mut count: usize) -> Option<()> {
        while count > 0 {
            let take = self.current()?.len().min(count);
            self.pos += take;
            count -= take;
        }
        Some(())
    }

    /// `count` characters, 16-bit when `wide`.
    fn chars(&mut self, mut count: usize, mut wide: bool) -> Option<String> {
        let mut text = String::with_capacity(count.min(1 << 16));
        while count > 0 {
            let at_boundary = self.pos >= self.part(self.part)?.len();
            let data = self.current()?;
            if at_boundary {
                // A new CONTINUE: its first byte holds the flags again.
                wide = data[0] & 1 != 0;
                self.pos += 1;
                continue;
            }
            let width = if wide { 2 } else { 1 };
            let take = (data.len() / width).min(count);
            if take == 0 {
                // A byte left over at the end of a record, too short for a
                // 16-bit character: some writers leave one before the next
                // CONTINUE, which starts with the flags byte again.
                self.pos += data.len();
                continue;
            }
            let bytes = &data[..take * width];
            if wide {
                text.push_str(&utf16(bytes));
            } else {
                text.extend(bytes.iter().map(|&b| char::from(b)));
            }
            self.pos += take * width;
            count -= take;
        }
        Some(text)
    }
}

/// Decodes BIFF5 8-bit text in the workbook's code page.
pub(super) fn decode_codepage(bytes: &[u8], codepage: u16) -> Result<String, String> {
    if bytes.is_ascii() {
        return Ok(String::from_utf8_lossy(bytes).into_owned());
    }
    match codepage {
        // Windows-1252 (and Latin-1, which it extends); 0x8001 marks it in
        // some BIFF5 files.
        1252 | 0x8001 | 28591 => Ok(bytes.iter().map(|&b| cp1252(b)).collect()),
        1200 => Ok(utf16(bytes)),
        _ => decode_codepage_legacy(bytes, codepage),
    }
}

#[cfg(feature = "legacy-formats")]
fn decode_codepage_legacy(bytes: &[u8], codepage: u16) -> Result<String, String> {
    let label = match codepage {
        874 | 1250..=1258 => format!("windows-{codepage}"),
        932 => "shift_jis".to_string(),
        936 => "gbk".to_string(),
        949 => "euc-kr".to_string(),
        950 => "big5".to_string(),
        10000 => "macintosh".to_string(),
        _ => return Err(format!("xls: unsupported text code page {codepage}")),
    };
    let encoding = encoding_rs::Encoding::for_label(label.as_bytes())
        .ok_or_else(|| format!("xls: unsupported text code page {codepage}"))?;
    Ok(encoding.decode_without_bom_handling(bytes).0.into_owned())
}

#[cfg(not(feature = "legacy-formats"))]
fn decode_codepage_legacy(_bytes: &[u8], codepage: u16) -> Result<String, String> {
    Err(format!(
        "this Excel 5.0/95 workbook stores text in code page {codepage}; decoding it needs \
         elixcee built with the `legacy-formats` feature"
    ))
}

fn cp1252(b: u8) -> char {
    const HIGH: [u16; 32] = [
        0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160,
        0x2039, 0x0152, 0x008D, 0x017D, 0x008F, 0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022,
        0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x009D, 0x017E, 0x0178,
    ];
    match b {
        0x80..=0x9F => char::from_u32(u32::from(HIGH[usize::from(b - 0x80)])).unwrap_or('\u{FFFD}'),
        _ => char::from(b),
    }
}

// ── Workbook globals ────────────────────────────────────────────────────────

struct BoundSheet {
    offset: u32,
    /// 0 visible, 1 hidden, 2 very hidden.
    state: u8,
    /// 0 worksheet, 1 macro sheet, 2 chart, 6 VBA module.
    kind: u8,
    name: String,
}

#[derive(PartialEq)]
enum SupBookKind {
    Internal,
    AddIn,
    External,
}

struct Globals {
    biff8: bool,
    codepage: u16,
    date1904: bool,
    strings: Vec<String>,
    formats: HashMap<u32, String>,
    xf_formats: Vec<u16>,
    /// The number format code of each XF, `None` for General.
    xf_codes: Vec<Option<String>>,
    sheets: Vec<BoundSheet>,
    extern_sheets: Vec<Option<String>>,
    extern_names: Vec<Vec<String>>,
    names: Vec<String>,
    /// The name of each BOUNDSHEET, which BIFF5 3D references index.
    sheet_names: Vec<String>,
    /// `(itab, rgce)` of each NAME, in the order of `names`.
    name_formulas: Vec<(u16, Vec<u8>)>,
}

fn parse_globals(path: &str, stream: &[u8], code_page: Option<u16>) -> Result<Globals, String> {
    let mut globals = Globals {
        biff8: true,
        codepage: code_page.unwrap_or(1252),
        date1904: false,
        strings: Vec::new(),
        formats: HashMap::new(),
        xf_formats: Vec::new(),
        xf_codes: Vec::new(),
        sheets: Vec::new(),
        extern_sheets: Vec::new(),
        extern_names: Vec::new(),
        names: Vec::new(),
        sheet_names: Vec::new(),
        name_formulas: Vec::new(),
    };
    let mut supbooks: Vec<(SupBookKind, Vec<String>)> = Vec::new();
    let mut xtis: Vec<(u16, i16, i16)> = Vec::new();
    let mut records = Records::new(stream);
    let mut first = true;
    while let Some(record) = records.next_record()? {
        let data = record.data();
        if first {
            first = false;
            if record.typ != BOF {
                return Err(format!(
                    "{path}: the Workbook stream does not start with a BOF record"
                ));
            }
            globals.biff8 = match u16_at(data, 0) {
                Some(0x0600) => true,
                Some(0x0500) => false,
                _ => {
                    return Err(format!(
                        "{path} is an Excel 2.x-4.0 workbook, which elixcee does not read; \
                         open it in Excel and save it as .xlsx"
                    ));
                }
            };
            continue;
        }
        match record.typ {
            FILEPASS => return Err(foreign::encrypted_workbook_error(path)),
            CODEPAGE => {
                if code_page.is_none() {
                    globals.codepage = u16_at(data, 0).unwrap_or(1252);
                }
            }
            DATEMODE => globals.date1904 = u16_at(data, 0) == Some(1),
            // A FORMAT that cannot be read leaves its cells General rather
            // than refusing the workbook, as Excel and calamine do.
            FORMAT => {
                let Some(id) = u16_at(data, 0) else { continue };
                let code = if globals.biff8 {
                    xl_unicode_string(&mut record.reader(2))
                } else {
                    data.get(2)
                        .and_then(|&len| data.get(3..3 + usize::from(len)))
                        .and_then(|bytes| decode_codepage(bytes, globals.codepage).ok())
                };
                if let Some(code) = code {
                    globals.formats.insert(u32::from(id), code);
                }
            }
            XF => globals
                .xf_formats
                .push(u16_at(data, 2).ok_or_else(|| malformed("XF"))?),
            BOUNDSHEET => {
                let offset = u32_at(data, 0).ok_or_else(|| malformed("BOUNDSHEET"))?;
                let state = data.get(4).ok_or_else(|| malformed("BOUNDSHEET"))? & 0x03;
                let kind = *data.get(5).ok_or_else(|| malformed("BOUNDSHEET"))?;
                let name = short_string(data, 6, globals.biff8, globals.codepage)?
                    .ok_or_else(|| malformed("BOUNDSHEET"))?
                    .0;
                globals.sheet_names.push(name.clone());
                globals.sheets.push(BoundSheet {
                    offset,
                    state,
                    kind,
                    name,
                });
            }
            SST => {
                let mut reader = record.reader(8);
                while !reader.at_end() {
                    globals
                        .strings
                        .push(rich_extended_string(&mut reader).ok_or_else(|| malformed("SST"))?);
                }
            }
            SUPBOOK if globals.biff8 => {
                let kind = match u16_at(data, 2) {
                    Some(0x0401) => SupBookKind::Internal,
                    Some(0x3A01) => SupBookKind::AddIn,
                    _ => SupBookKind::External,
                };
                supbooks.push((kind, Vec::new()));
            }
            EXTERNNAME if globals.biff8 => {
                if let Some((_, names)) = supbooks.last_mut() {
                    let name = short_string(data, 6, true, globals.codepage)?
                        .map(|(name, _)| name)
                        .unwrap_or_default();
                    names.push(name);
                }
            }
            EXTERNSHEET if globals.biff8 => {
                let count = usize::from(u16_at(data, 0).ok_or_else(|| malformed("EXTERNSHEET"))?);
                // The XTI list can continue into CONTINUE records.
                let mut reader = record.reader(2);
                for _ in 0..count {
                    let (Some(book), Some(first), Some(last)) =
                        (reader.u16(), reader.u16(), reader.u16())
                    else {
                        return Err(malformed("EXTERNSHEET"));
                    };
                    xtis.push((book, first as i16, last as i16));
                }
            }
            NAME => {
                globals
                    .names
                    .push(defined_name(data, globals.biff8, globals.codepage)?);
                // The formula follows the name: cce at 4, sheet at 8
                // (1-based; 0 for workbook scope). BIFF5 names have no
                // flags byte and are one byte per character.
                let cce = usize::from(u16_at(data, 4).unwrap_or(0));
                let len = usize::from(data[3]);
                let start = if globals.biff8 {
                    let wide = data.get(14).is_some_and(|f| f & 1 != 0);
                    15 + if wide { len * 2 } else { len }
                } else {
                    14 + len
                };
                let rgce = data.get(start..start + cce).unwrap_or_default().to_vec();
                globals
                    .name_formulas
                    .push((u16_at(data, 8).unwrap_or(0), rgce));
            }
            EOF => break,
            _ => {}
        }
    }

    globals.xf_codes = globals
        .xf_formats
        .iter()
        .map(|&id| {
            resolve_number_format(u32::from(id), &globals.formats)
                .filter(|code| !code.eq_ignore_ascii_case("General"))
        })
        .collect();
    let sheet_name = |index: i16| {
        usize::try_from(index)
            .ok()
            .and_then(|i| globals.sheets.get(i))
            .map(|sheet| sheet.name.as_str())
    };
    globals.extern_sheets = xtis
        .iter()
        .map(|&(book, first, last)| {
            if supbooks.get(usize::from(book)).map(|b| &b.0) != Some(&SupBookKind::Internal) {
                return None;
            }
            match (sheet_name(first), sheet_name(last)) {
                (Some(a), Some(_)) if first == last => Some(ptg::sheet_qualifier(a)),
                (Some(a), Some(b)) => Some(ptg::sheet_span_qualifier(a, b)),
                _ => None,
            }
        })
        .collect();
    globals.extern_names = xtis
        .iter()
        .map(|&(book, _, _)| match supbooks.get(usize::from(book)) {
            Some((SupBookKind::AddIn | SupBookKind::Internal, names)) => names.clone(),
            _ => Vec::new(),
        })
        .collect();
    Ok(globals)
}

/// `XLUnicodeString`: a 2-byte count, a flags byte and the characters.
fn xl_unicode_string(reader: &mut Reader<'_, '_>) -> Option<String> {
    let count = usize::from(reader.u16()?);
    let wide = reader.u8()? & 1 != 0;
    reader.chars(count, wide)
}

/// `XLUnicodeRichExtendedString` (a shared string): the text, skipping its
/// formatting runs and phonetic data.
fn rich_extended_string(reader: &mut Reader<'_, '_>) -> Option<String> {
    let count = usize::from(reader.u16()?);
    let flags = reader.u8()?;
    let runs = if flags & 0x08 != 0 {
        usize::from(reader.u16()?)
    } else {
        0
    };
    let ext = if flags & 0x04 != 0 {
        reader.u32()? as usize
    } else {
        0
    };
    let text = reader.chars(count, flags & 1 != 0)?;
    reader.skip(runs * 4)?;
    reader.skip(ext)?;
    Some(text)
}

/// `ShortXLUnicodeString` (1-byte count) at `at`, or BIFF5's 1-byte count
/// and code-page bytes. Returns the text and the offset after it.
fn short_string(
    data: &[u8],
    at: usize,
    biff8: bool,
    codepage: u16,
) -> Result<Option<(String, usize)>, String> {
    let Some(&count) = data.get(at) else {
        return Ok(None);
    };
    let count = usize::from(count);
    if !biff8 {
        let Some(bytes) = data.get(at + 1..at + 1 + count) else {
            return Ok(None);
        };
        return Ok(Some((decode_codepage(bytes, codepage)?, at + 1 + count)));
    }
    let Some(&flags) = data.get(at + 1) else {
        return Ok(None);
    };
    let start = at + 2;
    Ok(if flags & 1 != 0 {
        data.get(start..start + count * 2)
            .map(|bytes| (utf16(bytes), start + count * 2))
    } else {
        data.get(start..start + count).map(|bytes| {
            (
                bytes.iter().map(|&b| char::from(b)).collect(),
                start + count,
            )
        })
    })
}

/// The name of a `NAME` (Lbl) record. A built-in name is stored as a
/// one-character code and gets its `_xlnm.` name.
fn defined_name(data: &[u8], biff8: bool, codepage: u16) -> Result<String, String> {
    let flags = u16_at(data, 0).ok_or_else(|| malformed("NAME"))?;
    let len = usize::from(*data.get(3).ok_or_else(|| malformed("NAME"))?);
    let name = if biff8 {
        let wide = data.get(14).ok_or_else(|| malformed("NAME"))? & 1 != 0;
        if wide {
            utf16(
                data.get(15..15 + len * 2)
                    .ok_or_else(|| malformed("NAME"))?,
            )
        } else {
            let bytes = data.get(15..15 + len).ok_or_else(|| malformed("NAME"))?;
            bytes.iter().map(|&b| char::from(b)).collect()
        }
    } else {
        decode_codepage(
            data.get(14..14 + len).ok_or_else(|| malformed("NAME"))?,
            codepage,
        )?
    };
    if flags & 0x0020 == 0 {
        return Ok(name);
    }
    const BUILT_IN: [&str; 14] = [
        "Consolidate_Area",
        "Auto_Open",
        "Auto_Close",
        "Extract",
        "Database",
        "Criteria",
        "Print_Area",
        "Print_Titles",
        "Recorder",
        "Data_Form",
        "Auto_Activate",
        "Auto_Deactivate",
        "Sheet_Title",
        "_FilterDatabase",
    ];
    let code = name.chars().next().map_or(u32::MAX, u32::from) as usize;
    Ok(match BUILT_IN.get(code) {
        Some(builtin) => format!("_xlnm.{builtin}"),
        None => name,
    })
}

// ── Sheets ──────────────────────────────────────────────────────────────────

#[derive(Default)]
struct SheetData {
    cells: HashMap<(u32, u32), SheetCell>,
    formulas: HashMap<(u32, u32), String>,
    /// Each value cell's XF index, for cells whose XF is not the default.
    styles: HashMap<(u32, u32), u16>,
    merges: Vec<MergeRect>,
}

/// A shared or array formula range, 0-based inclusive.
struct FormulaRange {
    first: (u32, u32),
    last: (u32, u32),
    rgce: Vec<u8>,
    array: bool,
}

fn parse_sheet(
    stream: &[u8],
    globals: &Globals,
    context: &FormulaContext<'_>,
) -> Result<SheetData, String> {
    let mut data = SheetData::default();
    let mut records = Records::new(stream);
    let mut depth = 0usize;
    // The cell of the last FORMULA whose string value is in the STRING
    // record that follows it.
    let mut string_for: Option<(u32, u32)> = None;
    // (cell, top-left cell its PtgExp names)
    type Cell = (u32, u32);
    let mut pending: Vec<(Cell, Option<Cell>)> = Vec::new();
    let mut ranges: Vec<FormulaRange> = Vec::new();
    while let Some(record) = records.next_record()? {
        let body = record.data();
        // Embedded charts are nested BOF..EOF substreams.
        match record.typ {
            BOF => {
                depth += 1;
                continue;
            }
            EOF => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    break;
                }
                continue;
            }
            _ if depth > 1 => continue,
            _ => {}
        }
        // Only an XF with a number format other than General matters here
        // (Excel's default cell XF is 15, not 0, and LibreOffice defines
        // custom formats that are just "General").
        let formatted = |xf: u16| {
            globals
                .xf_codes
                .get(usize::from(xf))
                .is_some_and(Option::is_some)
        };
        let put = |data: &mut SheetData, row: u16, col: u16, xf: u16, cell: SheetCell| {
            let key = (u32::from(row) + 1, u32::from(col) + 1);
            if formatted(xf) {
                data.styles.insert(key, xf);
            }
            data.cells.insert(key, cell);
        };
        let head = || -> Result<(u16, u16, u16), String> {
            match (u16_at(body, 0), u16_at(body, 2), u16_at(body, 4)) {
                (Some(r), Some(c), Some(x)) => Ok((r, c, x)),
                _ => Err(format!("xls: malformed cell record 0x{:04X}", record.typ)),
            }
        };
        match record.typ {
            DIMENSIONS if globals.biff8 && data.cells.is_empty() => {
                // Used range: reserve room for a dense sheet, within reason.
                if let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
                    u32_at(body, 0),
                    u32_at(body, 4),
                    u16_at(body, 8),
                    u16_at(body, 10),
                ) {
                    let cells = u64::from(r2.saturating_sub(r1))
                        * u64::from(c2.saturating_sub(c1).min(256));
                    data.cells.reserve(cells.min(1 << 21) as usize);
                }
            }
            NUMBER => {
                let (row, col, xf) = head()?;
                let value = f64_at(body, 6).ok_or_else(|| malformed("NUMBER"))?;
                put(&mut data, row, col, xf, num_to_cell(value));
            }
            RK => {
                let (row, col, xf) = head()?;
                let raw = u32_at(body, 6).ok_or_else(|| malformed("RK"))?;
                put(&mut data, row, col, xf, rk_number(raw));
            }
            MULRK => {
                let row = u16_at(body, 0).ok_or_else(|| malformed("MULRK"))?;
                let first = u16_at(body, 2).ok_or_else(|| malformed("MULRK"))?;
                let count = body.len().saturating_sub(6) / 6;
                for i in 0..count {
                    let at = 4 + i * 6;
                    let (Some(xf), Some(raw)) = (u16_at(body, at), u32_at(body, at + 2)) else {
                        return Err(malformed("MULRK"));
                    };
                    let col = first
                        .checked_add(i as u16)
                        .ok_or_else(|| malformed("MULRK"))?;
                    put(&mut data, row, col, xf, rk_number(raw));
                }
            }
            LABELSST => {
                let (row, col, xf) = head()?;
                let index = u32_at(body, 6).ok_or_else(|| malformed("LABELSST"))?;
                let text = globals
                    .strings
                    .get(index as usize)
                    .ok_or_else(|| format!("xls: shared string index {index} is out of range"))?;
                put(&mut data, row, col, xf, SheetCell::Str(text.clone().into()));
            }
            LABEL | RSTRING => {
                let (row, col, xf) = head()?;
                // A damaged string drops its cell, not the workbook.
                if let Ok(text) = cell_string(&record, 6, globals) {
                    put(&mut data, row, col, xf, SheetCell::Str(text.into()));
                }
            }
            BOOLERR => {
                let (row, col, xf) = head()?;
                let (Some(&value), Some(&is_error)) = (body.get(6), body.get(7)) else {
                    return Err(malformed("BOOLERR"));
                };
                let cell = if is_error != 0 {
                    error_cell(value)
                } else {
                    SheetCell::Bool(value != 0)
                };
                put(&mut data, row, col, xf, cell);
            }
            FORMULA => {
                let (row, col, xf) = head()?;
                let value = body.get(6..14).ok_or_else(|| malformed("FORMULA"))?;
                string_for = None;
                let cell = if value[6..8] == [0xFF, 0xFF] {
                    match value[0] {
                        0 => {
                            string_for = Some((u32::from(row), u32::from(col)));
                            None
                        }
                        1 => Some(SheetCell::Bool(value[2] != 0)),
                        2 => Some(error_cell(value[2])),
                        _ => Some(SheetCell::Str(String::new().into())),
                    }
                } else {
                    Some(num_to_cell(f64::from_le_bytes(
                        value.try_into().unwrap_or_default(),
                    )))
                };
                if let Some(cell) = cell {
                    put(&mut data, row, col, xf, cell);
                } else if formatted(xf) {
                    data.styles
                        .insert((u32::from(row) + 1, u32::from(col) + 1), xf);
                }
                let cce = usize::from(u16_at(body, 20).ok_or_else(|| malformed("FORMULA"))?);
                let rgce = body.get(22..22 + cce).ok_or_else(|| malformed("FORMULA"))?;
                let pos = (u32::from(row), u32::from(col));
                if rgce.first() == Some(&PTG_EXP) {
                    // PtgExp names the range's top-left cell, which picks
                    // the right SHRFMLA where ranges overlap.
                    let master = u16_at(rgce, 1).zip(u16_at(rgce, 3));
                    pending.push((pos, master.map(|(r, c)| (u32::from(r), u32::from(c)))));
                } else if let Some(text) = ptg::decode(rgce, pos, context) {
                    data.formulas.insert((pos.0 + 1, pos.1 + 1), text);
                }
            }
            STRING => {
                if let Some((row, col)) = string_for.take() {
                    let Ok(text) = cell_string(&record, 0, globals) else {
                        continue;
                    };
                    data.cells
                        .insert((row + 1, col + 1), SheetCell::Str(text.into()));
                }
            }
            SHRFMLA | ARRAY => {
                let at = if record.typ == SHRFMLA { 8 } else { 12 };
                let (Some(r1), Some(r2), Some(&c1), Some(&c2)) =
                    (u16_at(body, 0), u16_at(body, 2), body.get(4), body.get(5))
                else {
                    continue;
                };
                let Some(rgce) =
                    u16_at(body, at).and_then(|cce| body.get(at + 2..at + 2 + usize::from(cce)))
                else {
                    continue;
                };
                ranges.push(FormulaRange {
                    first: (u32::from(r1), u32::from(c1)),
                    last: (u32::from(r2), u32::from(c2)),
                    rgce: rgce.to_vec(),
                    array: record.typ == ARRAY,
                });
            }
            MERGECELLS => {
                let count = usize::from(u16_at(body, 0).ok_or_else(|| malformed("MERGECELLS"))?);
                for i in 0..count {
                    let at = 2 + i * 8;
                    let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
                        u16_at(body, at),
                        u16_at(body, at + 2),
                        u16_at(body, at + 4),
                        u16_at(body, at + 6),
                    ) else {
                        return Err(malformed("MERGECELLS"));
                    };
                    if r1 <= r2 && c1 <= c2 && c2 <= 255 {
                        data.merges.push((
                            (u32::from(r1) + 1, u32::from(c1) + 1),
                            (u32::from(r2) + 1, u32::from(c2) + 1),
                        ));
                    }
                }
            }
            _ => {}
        }
    }
    for ((row, col), master) in pending {
        let contains = |range: &&FormulaRange| {
            (range.first.0..=range.last.0).contains(&row)
                && (range.first.1..=range.last.1).contains(&col)
        };
        let Some(range) = ranges
            .iter()
            .filter(contains)
            .find(|range| Some(range.first) == master)
            .or_else(|| ranges.iter().find(contains))
        else {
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

/// The text of a `LABEL`/`RSTRING`/`STRING` record from `at`: an
/// `XLUnicodeString` in BIFF8, a 2-byte count and code-page bytes in BIFF5.
fn cell_string(record: &Record<'_>, at: usize, globals: &Globals) -> Result<String, String> {
    if globals.biff8 {
        let mut reader = record.reader(at);
        return xl_unicode_string(&mut reader).ok_or_else(|| malformed("string"));
    }
    let data = record.data();
    let len = usize::from(u16_at(data, at).ok_or_else(|| malformed("string"))?);
    let bytes = data
        .get(at + 2..at + 2 + len)
        .ok_or_else(|| malformed("string"))?;
    decode_codepage(bytes, globals.codepage)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strings_continue_across_records_with_a_new_flags_byte() {
        // "abc" then "dé" split so the second part is 16-bit.
        let first: &[u8] = &[5, 0, 0, b'a', b'b', b'c'];
        let second: &[u8] = &[1, b'd', 0, 0xE9, 0];
        let more = [second];
        let mut reader = Reader::new(first, &more, 0);
        assert_eq!(xl_unicode_string(&mut reader).as_deref(), Some("abcdé"));
        assert!(reader.at_end());
    }

    #[test]
    fn a_byte_left_over_before_a_continue_is_skipped() {
        // "LCx": "LC" wide in one CONTINUE that ends with a stray byte (as
        // ExcelDataReader's Issue467 file has, after an empty CONTINUE),
        // "x" in the next.
        let first: &[u8] = &[3, 0];
        let empty: &[u8] = &[];
        let second: &[u8] = &[1, b'L', 0, b'C', 0, 0];
        let third: &[u8] = &[0, b'x'];
        let more = [empty, second, third];
        let mut reader = Reader::new(first, &more, 0);
        let count = usize::from(reader.u16().unwrap());
        assert_eq!(reader.chars(count, true).as_deref(), Some("LCx"));
        assert!(reader.at_end());
    }

    #[test]
    fn shared_string_skips_runs_and_phonetic_data() {
        // cch=2, flags rich+ext, cRun=1, cbExtRst=3, "hi", one run, 3 bytes.
        let body: &[u8] = &[
            2, 0, 0x0C, 1, 0, 3, 0, 0, 0, b'h', b'i', 1, 2, 3, 4, 9, 9, 9, 1, 0, 0, b'x',
        ];
        let mut reader = Reader::new(body, &[], 0);
        assert_eq!(rich_extended_string(&mut reader).as_deref(), Some("hi"));
        assert_eq!(rich_extended_string(&mut reader).as_deref(), Some("x"));
        assert!(reader.at_end());
    }

    #[test]
    fn biff5_text_uses_the_code_page() {
        assert_eq!(decode_codepage(b"abc", 932).unwrap(), "abc");
        assert_eq!(decode_codepage(&[0x80, 0xE9], 1252).unwrap(), "€é");
        let sjis = [0x93, 0xFA, 0x96, 0x7B];
        if cfg!(feature = "legacy-formats") {
            assert_eq!(decode_codepage(&sjis, 932).unwrap(), "日本");
        } else {
            assert!(decode_codepage(&sjis, 932).is_err());
        }
    }

    #[cfg(feature = "legacy-formats")]
    #[test]
    fn a_code_page_override_replaces_the_records() {
        let mut stream = record(BOF, &[0x00, 0x05, 0x05, 0x00]);
        stream.extend(record(CODEPAGE, &1252u16.to_le_bytes()));
        // offset, visible worksheet, a 4-byte Shift_JIS name.
        let mut sheet = vec![0, 0, 0, 0, 0, 0, 4];
        sheet.extend([0x93, 0xFA, 0x96, 0x7B]);
        stream.extend(record(BOUNDSHEET, &sheet));
        stream.extend(record(EOF, &[]));
        let name = |page| {
            parse_globals("t", &stream, page).unwrap().sheets[0]
                .name
                .clone()
        };
        assert_eq!(name(Some(932)), "日本");
        assert_ne!(name(None), "日本");
    }

    #[test]
    fn reads_the_libreoffice_sample() {
        let path = format!(
            "{}/tests/fixtures/legacy/sample.xls",
            env!("CARGO_MANIFEST_DIR")
        );
        let (sheets, _) = read_xls(&Source::path(&path), &ReadOptions::default(), None).unwrap();
        assert!(!sheets.is_empty());
        assert!(!date1904_for_path(&path).unwrap());
    }

    /// A BIFF8 record: type, length, body.
    fn record(typ: u16, body: &[u8]) -> Vec<u8> {
        let mut out = typ.to_le_bytes().to_vec();
        out.extend_from_slice(&(body.len() as u16).to_le_bytes());
        out.extend_from_slice(body);
        out
    }

    /// A FORMULA record at `(row, col)` with a cached 0 and `rgce`.
    fn formula(row: u16, col: u16, rgce: &[u8]) -> Vec<u8> {
        let mut body = Vec::new();
        body.extend_from_slice(&row.to_le_bytes());
        body.extend_from_slice(&col.to_le_bytes());
        body.extend_from_slice(&[0; 2]); // xf
        body.extend_from_slice(&[0; 8]); // cached 0.0
        body.extend_from_slice(&[0; 6]); // flags, chn
        body.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        body.extend_from_slice(rgce);
        record(FORMULA, &body)
    }

    fn shrfmla(first_row: u16, last_row: u16, rgce: &[u8]) -> Vec<u8> {
        let mut body = Vec::new();
        body.extend_from_slice(&first_row.to_le_bytes());
        body.extend_from_slice(&last_row.to_le_bytes());
        body.extend_from_slice(&[0, 0, 0, 1]); // columns A:A, reserved, cUse
        body.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
        body.extend_from_slice(rgce);
        record(SHRFMLA, &body)
    }

    #[test]
    fn overlapping_shared_formulas_use_the_range_ptg_exp_names() {
        // A1:A6 share 1+1; A3:A6 are then overwritten with a second shared
        // formula 2+2 whose range overlaps the first.
        let exp = |row: u16| [PTG_EXP, row as u8, 0, 0, 0];
        let one_plus_one = [0x1E, 1, 0, 0x1E, 1, 0, 0x03];
        let two_plus_two = [0x1E, 2, 0, 0x1E, 2, 0, 0x03];
        let mut stream = record(BOF, &[0x00, 0x06, 0x10, 0x00]);
        stream.extend(formula(0, 0, &exp(0)));
        stream.extend(shrfmla(0, 5, &one_plus_one));
        stream.extend(formula(1, 0, &exp(0)));
        stream.extend(formula(2, 0, &exp(2)));
        stream.extend(shrfmla(2, 5, &two_plus_two));
        stream.extend(formula(3, 0, &exp(2)));
        stream.extend(record(EOF, &[]));
        let globals =
            parse_globals("t.xls", &record(BOF, &[0x00, 0x06, 0x05, 0x00]), None).unwrap();
        let context = FormulaContext {
            dialect: Dialect::Biff8,
            sheets: &[],
            names: &[],
            extern_names: &[],
            biff5_sheets: &[],
            codepage: 1252,
        };
        let data = parse_sheet(&stream, &globals, &context).unwrap();
        let at = |row| data.formulas.get(&(row, 1)).map(String::as_str);
        assert_eq!(
            [at(1), at(2), at(3), at(4)],
            [Some("1+1"), Some("1+1"), Some("2+2"), Some("2+2")]
        );
    }
}
