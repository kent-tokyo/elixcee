// Minimal XLSX/ODS reader; .xls and .xlsb are in reader/xls.rs and reader/xlsb.rs.
// Supports: .xlsx, .xlsm (Office Open XML ZIP), .ods (OpenDocument ZIP).
// Row/col indices are 1-based, matching the VM's convention.

use crate::a1::column_letters;
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::io::{Cursor, Read, Seek};
use std::str::FromStr;
use std::sync::{
    Arc,
    atomic::{AtomicBool, Ordering},
};
use std::time::{Duration, Instant};

use elixcee_types::{ExcelError, Text};
use zip::ZipArchive;

pub(crate) mod biff_ftab;
mod cfb;
mod vba_project;
pub use vba_project::{VbaModule, VbaModuleKind, read_vba_modules};
pub(crate) mod fast_values;
mod foreign;
mod gnumeric;
mod json_markdown;
mod mhtml;
mod ptg;
pub(crate) mod review;
mod xls;
mod xlsb;
#[cfg(not(target_family = "wasm"))]
pub(crate) use foreign::decode_text;
#[cfg(test)]
mod damaged_xml_tests;
#[cfg(not(target_family = "wasm"))]
pub mod rows;
pub use fast_values::{
    CellValueRef, ExcelDateTime, SheetValues, TypedValueRef, read_sheet_typed_values,
    read_sheet_values, read_typed_values, read_values,
};

mod charts;
#[cfg(feature = "decrypt")]
mod decrypt;
mod features;
mod fragments;
mod limits;
mod model;
mod numbers;
mod ods;
mod options;
mod raw_zip;
mod rich_styles;
mod sheet;
mod source;
mod styles;
mod tables;
mod tables_text;
mod workbook;
mod xml;
pub(crate) use charts::*;
#[cfg(feature = "decrypt")]
pub use decrypt::decrypt_workbook;
pub use features::*;
pub(crate) use fragments::*;
pub(crate) use limits::*;
pub use model::*;
pub(crate) use ods::*;
pub use options::*;
pub(crate) use raw_zip::*;
pub(crate) use rich_styles::*;
pub(crate) use sheet::*;
pub(crate) use source::Source;
pub use styles::*;
pub use tables::*;
pub use workbook::*;
pub(crate) use xml::*;

// ── Public types ──────────────────────────────────────────────────────────────

#[derive(Debug, Clone, PartialEq)]
pub enum SheetCell {
    Integer(i64),
    Float(f64),
    Str(Text),
    Bool(bool),
    Error(ExcelError),
}

/// Read a spreadsheet file into sheets. Supports .xlsx, .xlsm, .xls, .xlsb and .ods.
///
/// The extension is validated before opening the path (matching is
/// case-insensitive), then the content decides how the file is read: an
/// `.xls` that is really an HTML table, XML Spreadsheet 2003 or CSV text (as
/// many web systems export) is read as what it is, and a password-protected
/// workbook or an Excel 2.x–4.0 worksheet gets an error that says so.
pub fn read_workbook(path: &str) -> Result<Vec<WorkbookSheet>, String> {
    read_workbook_with_options(path, &ReadOptions::default())
}

/// Read a workbook with explicit resource and cancellation controls.
pub fn read_workbook_with_options(
    path: &str,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    Ok(read_named_path(path, options)?.0)
}

/// [`read_workbook_with_options`] plus whether the workbook uses the 1904
/// date system.
pub(crate) fn read_named_path(
    path: &str,
    options: &ReadOptions,
) -> Result<(Vec<WorkbookSheet>, bool), String> {
    ReadBudget::new(options)?.check()?;
    let source = Source::path(path);
    let is = |known: &[&str]| {
        source
            .extension()
            .is_some_and(|value| known.iter().any(|k| value.eq_ignore_ascii_case(k)))
    };
    if !is(&OOXML_EXTENSIONS)
        && !is(&ODS_EXTENSIONS)
        && !is(&DELIMITED_EXTENSIONS)
        && !is(&TABLE_EXTENSIONS)
        && !is(&["numbers"])
        && !is(&SNIFFED_EXTENSIONS)
        && !is(&BINARY_EXTENSIONS)
    {
        return Err(unsupported_input_extension());
    }
    read_source(&source, options, None)
}

/// Read `source`, whatever its extension. The content decides the format,
/// except for the table formats, which only their names identify.
fn read_source(
    source: &Source<'_>,
    options: &ReadOptions,
    xls_code_page: Option<u16>,
) -> Result<(Vec<WorkbookSheet>, bool), String> {
    ReadBudget::new(options)?.check()?;
    let is = |known: &[&str]| {
        source
            .extension()
            .is_some_and(|value| known.iter().any(|k| value.eq_ignore_ascii_case(k)))
    };
    let plain = |sheets: Result<Vec<WorkbookSheet>, String>| sheets.map(|s| (s, false));
    // Table formats are read by their name: a `.dbf` has no text to judge.
    if is(&["json"]) {
        return plain(json_markdown::read_json(source, options));
    }
    if is(&["jsonl", "ndjson"]) {
        return plain(json_markdown::read_json_lines(source, options));
    }
    if is(&["md", "markdown"]) {
        return plain(json_markdown::read_markdown(source, options));
    }
    if is(&["dbf"]) {
        return plain(tables_text::read_dbf(source, options));
    }
    if is(&["slk"]) {
        return plain(tables_text::read_slk(source, options));
    }
    if is(&["dif"]) {
        return plain(tables_text::read_dif(source, options));
    }
    let ooxml = is(&OOXML_EXTENSIONS);
    let ods = is(&ODS_EXTENSIONS);
    // An OOXML or OpenDocument package that is a ZIP file is read as named,
    // without opening it twice; anything else is judged by its content.
    let format = if (ooxml || ods) && foreign::starts_like_zip(source)? {
        if ods {
            foreign::SourceFormat::Ods
        } else {
            foreign::SourceFormat::Xlsx
        }
    } else {
        foreign::detect(source)?
    };
    match format {
        foreign::SourceFormat::Xlsx => read_xlsx(source, options),
        foreign::SourceFormat::Ods => plain(read_ods(source, options)),
        foreign::SourceFormat::FlatOds => plain(read_flat_ods(source, options)),
        foreign::SourceFormat::Xlsb => xlsb::read_xlsb(source, options),
        foreign::SourceFormat::Xls => xls::read_xls(source, options, xls_code_page),
        foreign::SourceFormat::Numbers => plain(numbers::read_numbers(source, options)),
        foreign::SourceFormat::Mhtml => plain(mhtml::read_mhtml(source, options)),
        foreign::SourceFormat::Gnumeric => plain(gnumeric::read_gnumeric(source, options)),
        foreign::SourceFormat::Html => plain(foreign::read_html(source, options)),
        foreign::SourceFormat::SpreadsheetMl => plain(foreign::read_spreadsheetml(source, options)),
        foreign::SourceFormat::Text if is(&DELIMITED_EXTENSIONS) => {
            plain(foreign::read_delimited(source, options))
        }
        foreign::SourceFormat::Text => plain(foreign::read_text(source, options)),
    }
}

/// A workbook read by [`WorkbookReader`].
#[non_exhaustive]
pub struct WorkbookData {
    pub sheets: Vec<WorkbookSheet>,
    /// The workbook uses the 1904 date system: its date serials count days
    /// from 1904-01-01.
    pub date1904: bool,
}

/// Reads any workbook [`read_workbook`] supports from a path of any name or
/// from memory, judging the format by its content.
///
/// The formats only a name identifies (`.json`, `.jsonl`, `.ndjson`, `.md`,
/// `.markdown`, `.dbf`, `.slk`, `.dif`) are read when [`Self::read_path`]
/// is given such a name.
///
/// ```no_run
/// use elixcee::reader::WorkbookReader;
/// let bytes = std::fs::read("book.xls").unwrap();
/// let book = WorkbookReader::new().xls_code_page(932).read_bytes(&bytes).unwrap();
/// println!("{} sheets, date1904: {}", book.sheets.len(), book.date1904);
/// ```
#[derive(Clone, Default)]
pub struct WorkbookReader {
    options: ReadOptions,
    xls_code_page: Option<u16>,
}

impl WorkbookReader {
    pub fn new() -> Self {
        Self::default()
    }

    /// Resource limits and cancellation.
    pub fn options(mut self, options: ReadOptions) -> Self {
        self.options = options;
        self
    }

    /// Decode the 8-bit text of an Excel 5.0/95 `.xls` in this Windows code
    /// page (932 for Shift_JIS), whatever its `CODEPAGE` record says or when
    /// it has none. Excel 97 and later store Unicode and are not affected.
    pub fn xls_code_page(mut self, code_page: u16) -> Self {
        self.xls_code_page = Some(code_page);
        self
    }

    /// Read the file at `path`, which need not be UTF-8.
    pub fn read_path(&self, path: impl AsRef<std::path::Path>) -> Result<WorkbookData, String> {
        self.read(&Source::path(&path))
    }

    /// Read a workbook held in memory.
    pub fn read_bytes(&self, bytes: &[u8]) -> Result<WorkbookData, String> {
        self.read(&Source::Bytes(bytes))
    }

    /// Read a workbook from `reader`, from its current position to its end.
    pub fn read_from(&self, reader: impl Read + Seek) -> Result<WorkbookData, String> {
        self.options.validate()?;
        let max = self.options.limits.max_zip_total_bytes;
        let mut bytes = Vec::new();
        reader
            .take(max.saturating_add(1))
            .read_to_end(&mut bytes)
            .map_err(|e| e.to_string())?;
        if bytes.len() as u64 > max {
            return Err(format!("the workbook data is too large (maximum is {max})"));
        }
        self.read_bytes(&bytes)
    }

    fn read(&self, source: &Source<'_>) -> Result<WorkbookData, String> {
        let (sheets, date1904) = read_source(source, &self.options, self.xls_code_page)?;
        Ok(WorkbookData { sheets, date1904 })
    }
}

pub(crate) const OOXML_EXTENSIONS: [&str; 5] = ["xlsx", "xlsm", "xltx", "xltm", "xlam"];
const ODS_EXTENSIONS: [&str; 2] = ["ods", "ots"];
const BINARY_EXTENSIONS: [&str; 6] = ["xls", "xlsb", "xlt", "xla", "et", "ett"];
const DELIMITED_EXTENSIONS: [&str; 4] = ["csv", "tsv", "tab", "txt"];
/// Table formats, read by their name (a `.dbf` has no text to judge).
const TABLE_EXTENSIONS: [&str; 8] = [
    "json", "jsonl", "ndjson", "md", "markdown", "dbf", "slk", "dif",
];
const SNIFFED_EXTENSIONS: [&str; 7] = ["fods", "html", "htm", "xml", "mht", "mhtml", "gnumeric"];

pub(crate) fn has_table_extension(path: &str) -> bool {
    std::path::Path::new(path)
        .extension()
        .and_then(|value| value.to_str())
        .is_some_and(|value| {
            TABLE_EXTENSIONS
                .iter()
                .any(|known| value.eq_ignore_ascii_case(known))
        })
}

pub(crate) fn has_ooxml_extension(path: &str) -> bool {
    std::path::Path::new(path)
        .extension()
        .and_then(|value| value.to_str())
        .is_some_and(|value| {
            OOXML_EXTENSIONS
                .iter()
                .any(|known| value.eq_ignore_ascii_case(known))
        })
}

/// Whether `path` is a source with no OOXML parts to read again (binary,
/// OpenDocument, text, HTML and XML workbooks, including ones saved under an
/// `.xlsx` name).
pub(crate) fn lacks_ooxml_parts(path: &str) -> bool {
    !has_ooxml_extension(path) || !foreign::starts_like_zip(&Source::path(path)).unwrap_or(true)
}

/// `.xls`, `.xlsb`, `.xlt` and `.xla`: binary workbooks read by
/// `reader/xls.rs` and `reader/xlsb.rs`.
fn is_binary_path(path: &str) -> bool {
    std::path::Path::new(path)
        .extension()
        .and_then(|value| value.to_str())
        .is_some_and(|value| {
            BINARY_EXTENSIONS
                .iter()
                .any(|known| value.eq_ignore_ascii_case(known))
        })
}

pub(crate) fn unsupported_input_extension() -> String {
    "unsupported input extension; use .xlsx, .xlsm, .xltx, .xltm, .xlam, .xls, .xlsb, .xlt, \
     .xla, .ods, .ots, .fods, .csv, .tsv, .tab, .txt, .html, .htm, .xml, .mht, .mhtml, .et, .ett, .gnumeric, .numbers, .json, .jsonl, .ndjson, .md, .markdown, .dbf, .slk, or .dif"
        .to_string()
}

fn read_flat_ods(source: &Source<'_>, options: &ReadOptions) -> Result<Vec<WorkbookSheet>, String> {
    let path = &source.to_string();
    let mut budget = ReadBudget::new(options)?;
    let size = source.len()?;
    if size > budget.limits.max_zip_entry_bytes {
        return Err(format!(
            "{path} is too large ({size} bytes; maximum is {})",
            budget.limits.max_zip_entry_bytes
        ));
    }
    budget.charge(size, path)?;
    let xml = decode_xml_part(source.read()?.into_owned())?;
    let validator = XmlBudgetValidator::within(path, &xml, &budget.limits)?;
    budget.check()?;
    ods_parse_validating(&xml, budget.limits.max_sheet_cells, Some(validator))
}

/// Read an in-memory XLSX/XLSM (Office Open XML ZIP) buffer into sheets — the buffer-
/// first entry point the WASM bridge (`crates/elixcee-wasm`) and `@elixcee/xlsx`'s
/// `XLSX.read()` are built on (see `docs/xlsx-architecture.md`'s "reader.rs buffer-API
/// resolution"). ODS is intentionally not handled here: it's not part of the xlsx-compat
/// surface this entry point exists for, and `read_workbook(path)` above still handles it
/// unchanged for path-based callers.
///
/// Returns `BufferWorkbook`, not `Vec<WorkbookSheet>` — see that type's doc comment for
/// why: the per-cell formula text, declared `<dimension>`, and now (Milestone read-item 6)
/// per-cell number-format-id and workbook-level custom number formats / date1904 this
/// buffer-first API exposes have no home on `WorkbookSheet` itself without touching every
/// one of its other construction sites (`src/vm/mod.rs`'s tests, `src/snapshot.rs`), which
/// are out of scope this phase.
pub fn read_workbook_from_bytes(bytes: &[u8]) -> Result<BufferWorkbook, String> {
    read_workbook_from_bytes_with_options(bytes, &ReadOptions::default())
}

/// Read an in-memory XLSX/XLSM buffer with explicit resource and cancellation controls.
pub fn read_workbook_from_bytes_with_options(
    bytes: &[u8],
    options: &ReadOptions,
) -> Result<BufferWorkbook, String> {
    ReadBudget::new(options)?.check()?;
    let archive = ZipArchive::new(Cursor::new(bytes)).map_err(|e| e.to_string())?;
    read_workbook_from_archive(archive, options)
}

/// The buffer-API-only output of `read_workbook_from_bytes`: per-sheet data plus the two
/// workbook-level pieces item 6 needs (custom number formats, date1904) that don't belong
/// on any single sheet. See `BufferSheet`'s doc comment for why this whole tree is kept
/// separate from `WorkbookSheet` rather than growing it.
pub struct BufferWorkbook {
    pub sheets: Vec<BufferSheet>,
    /// Custom number-format definitions from `xl/styles.xml`'s `<numFmts><numFmt
    /// numFmtId="N" formatCode="..."/></numFmts>` — ids below 164 are reserved for
    /// built-ins the oracle's own SSF engine already knows (not duplicated here); this map
    /// only ever holds the file's OWN custom entries, exactly what `xlsx_styles` parsed.
    /// Empty when the sheet has no custom formats or `styles.xml` is absent.
    pub number_formats: HashMap<u32, String>,
    /// Whether the workbook declared `<workbookPr date1904="1"/>` (the 1904 date system) —
    /// from `xl/workbook.xml`, read once for the whole workbook (all sheets share it, this
    /// isn't a per-sheet setting). `false` (the default 1900 system) when absent.
    pub date1904: bool,
    /// Defined-name declarations captured while `workbook.xml` is already in memory.
    pub defined_names: Vec<XlsxDefinedName>,
}

/// A `WorkbookSheet` plus buffer-API-only data (`read_workbook_from_bytes`) that has no
/// home on `WorkbookSheet` itself: adding a field there would force every existing
/// `WorkbookSheet { .. }` construction site — including `src/vm/mod.rs`'s direct test
/// literals and `src/snapshot.rs` — to list it too, none of which are in this phase's scope
/// (`src/vm/` is frozen/owned elsewhere) or even want this data (the path-based VM/CLI flow
/// has no use for `!ref`/formula text). Kept as a thin wrapper instead, used only by
/// `read_workbook_from_bytes` and its WASM-bridge caller.
pub struct BufferSheet {
    pub sheet: WorkbookSheet,
    /// Per-cell raw `<f>...</f>` formula text, 1-based `(row, col)` keys matching
    /// `sheet.cells` — the formula string exactly as written in the XML (no leading `=`,
    /// matching the oracle's own `.f` convention), unescaped the same way cell/shared-string
    /// text already is. Shared/array-formula follower cells (`<f t="shared" si="N"/>`, no
    /// inline text) are absent here, same as a cell with no `<f>` at all — reader.rs doesn't
    /// resolve/shift a shared formula's text for non-master cells (a substantially larger
    /// feature); this only ever captures literal inline formula text, which is exactly what
    /// every writer this codebase's own tests exercise (`aoa_to_sheet` + `XLSX.write`)
    /// produces — confirmed live it never emits shared formulas.
    pub formulas: HashMap<(u32, u32), String>,
    /// The worksheet's declared `<dimension ref="..."/>` range, 1-based inclusive, when
    /// present AND trusted — see `parse_dimension_ref`'s doc comment for the oracle's own
    /// colon-required-in-ref quirk this replicates exactly. `None` when the tag is absent,
    /// unparseable, degenerate/reversed, or (matching the oracle) a colon-less single-cell
    /// ref like `ref="A1"`.
    pub dimension: Option<MergeRect>,
    /// Per-cell resolved `numFmtId` (Milestone read-item 6), 1-based `(row, col)` keys —
    /// only cells with a NON-ZERO id are present (0 == "General", the same as no entry at
    /// all — matching the oracle's own `fmtid = 0` default when a cell has no `s`
    /// attribute, an out-of-range one, or an `<xf>` with no `numFmtId`). Resolving this id
    /// to an actual format STRING (built-in or, via `BufferWorkbook::number_formats`,
    /// custom) and deciding whether it's date-like is deliberately left to the JS layer
    /// (`packages/xlsx/src/internal/read-shape.cjs`), which already depends on the real
    /// `ssf` engine — see that file's doc comment for why porting SSF's own
    /// format-code-to-date-format heuristic into Rust would be a second, unverified
    /// implementation of logic already proven correct.
    pub style_ids: HashMap<(u32, u32), u32>,
    /// Bounded bar/line chart projections recovered from worksheet drawings.
    /// Unsupported or malformed chart parts are intentionally omitted.
    pub charts: Vec<ChartDef>,
    /// Plain-text legacy comments/notes for browser round-trip projection.
    pub comment_notes: Vec<CommentNote>,
    pub conditional_formats: Vec<ConditionalFormatDef>,
    pub cell_styles: HashMap<(u32, u32), CellStyleDef>,
    pub freeze_pane: Option<FreezePane>,
}

// ── Minimal pull XML parser ───────────────────────────────────────────────────

#[cfg(test)]
mod data_validation_parsing_tests;
#[cfg(test)]
mod defined_names_tests;
#[cfg(test)]
mod from_bytes_tests;
#[cfg(test)]
mod input_extension_tests;
#[cfg(test)]
mod legacy_format_tests;
#[cfg(test)]
mod merge_tests;
#[cfg(test)]
mod opaque_fragment_tests;
#[cfg(test)]
mod raw_zip_passthrough_tests;
#[cfg(test)]
mod sheet_data_skip_tests;
#[cfg(test)]
mod sheet_id_tests;
#[cfg(test)]
mod table_parsing_tests;
