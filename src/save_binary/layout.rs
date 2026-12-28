//! Styles, sizes and names, read back from the `.xlsx` form of the workbook
//! so both outputs agree on what was edited.

use super::*;
use crate::reader::{ReadOptions, WorkbookSheet};

/// The most styled blank cells and sized rows kept per sheet.
const MAX_BLANKS: usize = 1_000_000;

pub(super) struct Layout {
    formats: Vec<CellFormat>,
    sheets: Vec<WorkbookSheet>,
    names: Vec<(String, Option<usize>, String)>,
}

impl Layout {
    pub(super) fn of(vm: &Vm) -> Result<Self, String> {
        let file = tempfile_path();
        let path = file.to_str().ok_or("temporary path is not UTF-8")?;
        let layout = save_workbook_fast(vm, path).and_then(|()| Self::read(path));
        let _ = std::fs::remove_file(&file);
        layout
    }

    fn read(path: &str) -> Result<Self, String> {
        let part = |name: &str| -> Result<Option<String>, String> {
            let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
            let mut archive = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
            let Ok(mut entry) = archive.by_name(name) else {
                return Ok(None);
            };
            let mut text = String::new();
            std::io::Read::read_to_string(&mut entry, &mut text).map_err(|e| e.to_string())?;
            Ok(Some(text))
        };
        let styles = part("xl/styles.xml")?.unwrap_or_default();
        let theme = part("xl/theme/theme1.xml")?;
        let workbook = crate::reader::read_workbook_for_vm(path, &ReadOptions::default())?;
        let names = workbook
            .defined_names
            .into_iter()
            // Print areas and the like have their own binary form.
            .filter(|name| !name.name.starts_with("_xlnm."))
            .map(|name| (name.name, name.local_sheet_id, name.raw_text))
            .collect();
        Ok(Self {
            formats: crate::reader::cell_formats(&styles, theme.as_deref()),
            sheets: workbook
                .sheets
                .into_iter()
                .map(|(sheet, _)| sheet)
                .collect(),
            names,
        })
    }
}

fn tempfile_path() -> std::path::PathBuf {
    use std::sync::atomic::{AtomicU32, Ordering};
    static NEXT: AtomicU32 = AtomicU32::new(0);
    std::env::temp_dir().join(format!(
        "elixcee-layout-{}-{}.xlsx",
        std::process::id(),
        NEXT.fetch_add(1, Ordering::Relaxed)
    ))
}

impl Book<'_> {
    pub(super) fn apply(&mut self, layout: Layout) {
        let mut ids: HashMap<(u16, CellFormat), u16> = HashMap::new();
        for (n, xf) in self.xfs.iter().enumerate() {
            ids.entry(xf.clone()).or_insert(n as u16);
        }
        // The workbook's default style, font included.
        if let Some(default) = layout.formats.first() {
            for xf in &mut self.xfs {
                xf.1 = default.clone();
            }
            ids.clear();
            for (n, xf) in self.xfs.iter().enumerate() {
                ids.entry(xf.clone()).or_insert(n as u16);
            }
        }
        let xfs = &mut self.xfs;
        let mut xf = |format: u16, style: u32| -> u16 {
            let Some(style) = layout.formats.get(style as usize) else {
                return format;
            };
            let key = (format, style.clone());
            if let Some(&id) = ids.get(&key) {
                return id;
            }
            // Excel holds at most 65,490 cell formats; keep well below.
            if xfs.len() >= 4000 {
                return format;
            }
            let id = xfs.len() as u16;
            xfs.push(key.clone());
            ids.insert(key, id);
            id
        };
        for (sheet, source) in self.sheets.iter_mut().zip(&layout.sheets) {
            for (&position, &style) in &source.raw_style_indices {
                let room = sheet.cells.len() < MAX_BLANKS;
                match sheet.cells.get_mut(&position) {
                    // A cell's index so far is its number format.
                    Some(cell) => cell.1 = xf(cell.1, style),
                    None if room => {
                        let id = xf(0, style);
                        if id != 0 {
                            sheet.cells.insert(position, (None, id));
                        }
                    }
                    None => {}
                }
            }
            for (&row, &height) in &source.row_heights {
                sheet.rows.entry(row).or_default().height = Some(height);
            }
            for &(first, last) in &source.hidden_rows {
                for row in first..=last {
                    if sheet.rows.len() >= MAX_BLANKS {
                        break;
                    }
                    sheet.rows.entry(row).or_default().hidden = true;
                }
            }
            for (&row, &style) in &source.row_styles {
                let id = xf(0, style);
                sheet.rows.entry(row).or_default().xf = id;
            }
            // Column records must not overlap: cut at every boundary.
            let ranges = source
                .column_widths
                .iter()
                .map(|&(a, b, _)| (a, b))
                .chain(source.hidden_columns.iter().copied())
                .chain(source.column_styles.iter().map(|&(a, b, _)| (a, b)));
            let mut cuts: Vec<u32> = ranges.flat_map(|(a, b)| [a, b.saturating_add(1)]).collect();
            cuts.sort_unstable();
            cuts.dedup();
            for pair in cuts.windows(2) {
                let (first, last) = (pair[0], pair[1] - 1);
                let width = source
                    .column_widths
                    .iter()
                    .find(|&&(a, b, _)| a <= first && first <= b)
                    .map(|&(_, _, width)| width);
                let hidden = source
                    .hidden_columns
                    .iter()
                    .any(|&(a, b)| a <= first && first <= b);
                let style = source
                    .column_styles
                    .iter()
                    .find(|&&(a, b, _)| a <= first && first <= b)
                    .map_or(0, |&(_, _, style)| xf(0, style));
                if width.is_some() || hidden || style != 0 {
                    sheet.columns.push(Column {
                        first,
                        last,
                        width,
                        hidden,
                        xf: style,
                    });
                }
            }
        }
        self.names = layout.names;
    }
}
