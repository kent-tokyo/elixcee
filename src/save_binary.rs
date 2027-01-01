//! Binary workbook output: `.xlsb` and Excel 97-2003 `.xls`.
//!
//! Values, formulas, cell formats (font, solid fill, borders, alignment,
//! number format), column widths, row heights, hidden rows and columns,
//! merged ranges, defined names and sheet visibility are written. A formula with no token form here (defined names, structured or
//! external references, array constants, functions newer than the built-in
//! table) is left out and its cached value kept. An `.xls` sheet ends at row
//! 65,536 and column IV; a workbook with more is refused.

use std::collections::{BTreeMap, HashMap};

use super::*;
use crate::reader::CellFormat;

mod cfb;
mod formula;
#[cfg(not(target_family = "wasm"))]
mod layout;
mod xls;
mod xlsb;

fn has_extension(path: &str, extension: &str) -> bool {
    std::path::Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case(extension))
}

pub(super) fn is_binary_workbook_path(path: &str) -> bool {
    ["xlsb", "xls", "xlt"]
        .iter()
        .any(|known| has_extension(path, known))
}

pub(super) fn save_binary_impl(vm: &Vm, path: &str) -> Result<(), String> {
    #[cfg_attr(target_family = "wasm", allow(unused_mut))]
    let mut book = Book::from_vm(vm)?;
    // Styles and layout are what the `.xlsx` writer would save; a workbook it
    // cannot write keeps its values.
    #[cfg(not(target_family = "wasm"))]
    if let Ok(layout) = layout::Layout::of(vm) {
        book.apply(layout);
    }
    let template = has_extension(path, "xlt");
    let data = if template || has_extension(path, "xls") {
        xls::workbook_bytes(&book, template)?
    } else {
        xlsb::workbook_bytes(&book)?
    };
    write_output_atomically(path, &data)
}

/// Excel's longest cell text, in UTF-16 units.
const MAX_TEXT: usize = 32_767;
/// The most cells a single merged range may cover and still be written.
const MAX_MERGE_CELLS: u64 = 1_000_000;

struct Book<'a> {
    sheets: Vec<Sheet<'a>>,
    date1904: bool,
    /// Number format codes; number format `n + 1` is `formats[n]`, and 0 is
    /// General.
    formats: Vec<String>,
    /// The cell formats cells point at: a number format and a style. The
    /// first is the default.
    xfs: Vec<(u16, CellFormat)>,
    /// Defined names with the text they stand for, and the sheet a local
    /// one belongs to.
    names: Vec<(String, Option<usize>, String)>,
}

struct Sheet<'a> {
    name: String,
    /// 0 visible, 1 hidden, 2 very hidden.
    state: u32,
    /// By 1-based `(row, column)`, with each cell's index into `Book::xfs`.
    /// A cell with no content has only a style.
    cells: BTreeMap<(u32, u32), (Option<&'a vm::CellContent>, u16)>,
    /// 1-based `(first, last)` columns with their width in characters,
    /// whether hidden, and cell format.
    columns: Vec<Column>,
    /// Rows with a height, hidden flag or cell format of their own.
    rows: BTreeMap<u32, Row>,
    merges: Vec<((u32, u32), (u32, u32))>,
}

impl<'a> Book<'a> {
    fn from_vm(vm: &'a Vm) -> Result<Self, String> {
        let mut formats: Vec<String> = Vec::new();
        let mut format_ids: HashMap<String, u16> = HashMap::new();
        let mut sheets = Vec::with_capacity(vm.xl.sheet_order.len());
        for key in &vm.xl.sheet_order {
            // Collected first: the map is then built in one pass from cells
            // already in order, not one insertion at a time.
            let mut cells = Vec::new();
            // Looked up once a sheet, not once a cell.
            let number_formats = vm.xl.cell_number_formats.get(key);
            if let Some(source) = vm.get_sheet_cells(key) {
                cells.reserve(source.len());
                for (position, content) in source.iter() {
                    if matches!(content.value, Variant::Empty) && content.formula.is_none() {
                        continue;
                    }
                    if let Variant::Str(text) = &content.value
                        && text.encode_utf16().count() > MAX_TEXT
                    {
                        return Err(format!(
                            "a cell holds more than {MAX_TEXT} characters, Excel's limit"
                        ));
                    }
                    let mut code = number_formats
                        .and_then(|formats| formats.get(position))
                        .map(String::as_str);
                    if code.is_none() && matches!(content.value, Variant::Date(_)) {
                        code = Some("yyyy-mm-dd");
                    }
                    let format = match code {
                        Some(code) if !code.eq_ignore_ascii_case("general") => {
                            match format_ids.get(code) {
                                Some(&id) => id,
                                None => {
                                    // Excel holds at most 65,490 cell formats.
                                    let id = u16::try_from(formats.len() + 1)
                                        .map_err(|_| "too many number formats".to_string())?;
                                    formats.push(code.to_string());
                                    format_ids.insert(code.to_string(), id);
                                    id
                                }
                            }
                        }
                        _ => 0,
                    };
                    cells.push((*position, (Some(content), format)));
                }
            }
            let merges = vm
                .xl
                .merged_ranges
                .get(key)
                .map(|ranges| {
                    ranges
                        .iter()
                        .copied()
                        .filter(|&((top, left), (bottom, right))| {
                            top <= bottom
                                && left <= right
                                && u64::from(bottom - top + 1) * u64::from(right - left + 1)
                                    <= MAX_MERGE_CELLS
                        })
                        .collect()
                })
                .unwrap_or_default();
            sheets.push(Sheet {
                name: vm.sheet_display_name(key),
                state: match vm.xl.sheet_states.get(key).map(|state| state.as_str()) {
                    Some("hidden") => 1,
                    Some("veryHidden") => 2,
                    _ => 0,
                },
                cells: cells.into_iter().collect(),
                merges,
                columns: Vec::new(),
                rows: BTreeMap::new(),
            });
        }
        if sheets.is_empty() {
            return Err("the workbook has no sheets".to_string());
        }
        let xfs = (0..=formats.len() as u16)
            .map(|format| (format, CellFormat::default()))
            .collect();
        Ok(Book {
            sheets,
            date1904: vm.workbook_date1904(),
            formats,
            xfs,
            names: Vec::new(),
        })
    }

    /// The tab to open on: the first visible sheet.
    fn active_sheet(&self) -> usize {
        self.sheets.iter().position(|s| s.state == 0).unwrap_or(0)
    }
}

#[derive(Clone, Copy)]
struct Column {
    first: u32,
    last: u32,
    width: Option<f64>,
    hidden: bool,
    xf: u16,
}

#[derive(Clone, Copy, Default)]
struct Row {
    /// In points.
    height: Option<f64>,
    hidden: bool,
    xf: u16,
}

#[cfg(test)]
mod tests;
