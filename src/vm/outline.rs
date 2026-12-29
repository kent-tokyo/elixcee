//! Row and column outline (grouping) levels: `<row outlineLevel collapsed>`,
//! `<col outlineLevel collapsed>` and `<sheetFormatPr outlineLevelRow/Col>`
//! (openpyxl's `ws.row_dimensions.group(...)` / `.outline_level`).
//!
//! A loaded sheet's levels are read from its XML only when needed: before a
//! structural edit, an outline call, or (by the writer) at save. A sheet whose
//! XML has no `outlineLevel` at all is skipped with one substring search.

use super::*;

/// Excel's deepest outline level.
pub const MAX_OUTLINE_LEVEL: u8 = 7;

/// One row's or column's outline state: its level (1-7) and whether the
/// group it closes is collapsed (Excel's `collapsed="1"`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct OutlineEntry {
    pub level: u8,
    pub collapsed: bool,
}

/// The outline state of one sheet, by 1-based row and column number. Only
/// rows/columns with a level or a collapsed flag have an entry.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct SheetOutline {
    pub rows: BTreeMap<u32, OutlineEntry>,
    pub cols: BTreeMap<u32, OutlineEntry>,
}

impl SheetOutline {
    pub fn is_empty(&self) -> bool {
        self.rows.is_empty() && self.cols.is_empty()
    }

    pub fn max_row_level(&self) -> u8 {
        self.rows.values().map(|e| e.level).max().unwrap_or(0)
    }

    pub fn max_col_level(&self) -> u8 {
        self.cols.values().map(|e| e.level).max().unwrap_or(0)
    }

    /// Reads the outline attributes of a worksheet's `<row>` and `<col>`
    /// elements. `None` when the XML has none (the common case).
    pub(crate) fn from_sheet_xml(xml: &str) -> Option<SheetOutline> {
        if !xml.contains("outlineLevel") && !xml.contains("collapsed") {
            return None;
        }
        let mut out = SheetOutline::default();
        // <cols> comes before <sheetData>; scan it separately.
        if let Some(cols) = reader::extract_raw_element(xml, "cols") {
            for tag in element_tags(&cols, "col") {
                let entry = entry_of(tag);
                if entry == OutlineEntry::default() {
                    continue;
                }
                let min = xml_attr_value(tag, "min").and_then(|v| v.parse::<u32>().ok());
                let max = xml_attr_value(tag, "max").and_then(|v| v.parse::<u32>().ok());
                if let (Some(min), Some(max)) = (min, max) {
                    for col in min..=max.min(16_384) {
                        out.cols.insert(col, entry);
                    }
                }
            }
        }
        let data_start = xml.find("<sheetData").unwrap_or(0);
        let data_end = xml.rfind("</sheetData>").unwrap_or(xml.len());
        let mut row = 0u32;
        for tag in element_tags(&xml[data_start..data_end], "row") {
            row = xml_attr_value(tag, "r")
                .and_then(|v| v.parse().ok())
                .unwrap_or(row.saturating_add(1));
            let entry = entry_of(tag);
            if entry != OutlineEntry::default() {
                out.rows.insert(row, entry);
            }
        }
        Some(out)
    }
}

/// The opening tags `<name ...>` / `<name .../>` in `xml`.
fn element_tags<'a>(xml: &'a str, name: &'a str) -> impl Iterator<Item = &'a str> + 'a {
    let open = format!("<{name}");
    let mut rest = xml;
    std::iter::from_fn(move || {
        loop {
            let start = rest.find(&open)?;
            let after = &rest[start + open.len()..];
            let next = after.chars().next()?;
            let Some(end) = after.find('>') else {
                rest = "";
                return None;
            };
            let tag = &rest[start..start + open.len() + end + 1];
            rest = &after[end + 1..];
            if next == ' ' || next == '>' || next == '/' || next == '\n' || next == '\t' {
                return Some(tag);
            }
        }
    })
}

fn entry_of(tag: &str) -> OutlineEntry {
    let level = xml_attr_value(tag, "outlineLevel")
        .and_then(|v| v.parse::<u8>().ok())
        .unwrap_or(0)
        .min(MAX_OUTLINE_LEVEL);
    let collapsed = matches!(
        xml_attr_value(tag, "collapsed").as_deref(),
        Some("1" | "true")
    );
    OutlineEntry { level, collapsed }
}

fn shift_entries(
    map: &BTreeMap<u32, OutlineEntry>,
    edit: formula::StructuralEdit,
) -> BTreeMap<u32, OutlineEntry> {
    let mut shifted = BTreeMap::new();
    for (&index, &entry) in map {
        match formula::shift_cell_coord(index, edit) {
            formula::CellShift::Unchanged => {
                shifted.insert(index, entry);
            }
            formula::CellShift::Deleted => {}
            formula::CellShift::Moved(new_index) => {
                shifted.insert(new_index, entry);
            }
        }
    }
    shifted
}

impl Vm {
    /// Makes `outlines[key]` authoritative, reading the loaded sheet's own
    /// levels the first time.
    pub(crate) fn ensure_outline_loaded(&mut self, key: &str) -> Result<(), String> {
        if self.0.xl.outlines.contains_key(key) {
            return Ok(());
        }
        let outline = match self.loaded_sheet_xml(key)? {
            Some(xml) => SheetOutline::from_sheet_xml(&xml).unwrap_or_default(),
            None => SheetOutline::default(),
        };
        self.0.xl.outlines.insert(key.to_string(), outline);
        Ok(())
    }

    /// Takes the outline levels the reader found while loading.
    pub(crate) fn set_loaded_outlines(&mut self, outlines: Vec<(String, SheetOutline)>) {
        self.0.xl.outlines.clear();
        for (name, outline) in outlines {
            self.0.xl.outlines.insert(name.to_lowercase(), outline);
        }
    }

    /// Shifts `key`'s outline levels for a row or column insert/delete.
    pub(super) fn shift_outlines_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        // A sheet whose source can't be read any more keeps no outline.
        if self.ensure_outline_loaded(key).is_err() {
            self.0
                .xl
                .outlines
                .insert(key.to_string(), SheetOutline::default());
        }
        let Some(outline) = self.0.xl.outlines.get_mut(key) else {
            return;
        };
        match axis {
            formula::RefAxis::Row => outline.rows = shift_entries(&outline.rows, edit),
            formula::RefAxis::Col => outline.cols = shift_entries(&outline.cols, edit),
        }
    }

    /// Sets the outline level of rows (`columns == false`) or columns
    /// `first..=last` on sheet `key` (0 removes them from the outline). With
    /// `hidden`, the rows/columns are also hidden and the row/column after
    /// the group is marked collapsed, as Excel does when a group is closed.
    pub fn set_outline_level(
        &mut self,
        key: &str,
        columns: bool,
        first: u32,
        last: u32,
        level: u8,
        hidden: Option<bool>,
    ) -> Result<(), String> {
        let limit = if columns { 16_384 } else { 1_048_576 };
        if first == 0 || last < first || last > limit {
            return Err(format!("invalid range {first}..{last}"));
        }
        if level > MAX_OUTLINE_LEVEL {
            return Err(format!(
                "outline level must be 0 to {MAX_OUTLINE_LEVEL}, got {level}"
            ));
        }
        if !self.0.xl.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        self.ensure_outline_loaded(key)?;
        let outline = self.0.xl.outlines.get_mut(key).expect("loaded above");
        let map = if columns {
            &mut outline.cols
        } else {
            &mut outline.rows
        };
        for index in first..=last {
            let collapsed = map.get(&index).is_some_and(|e| e.collapsed);
            if level == 0 && !collapsed {
                map.remove(&index);
            } else {
                map.insert(index, OutlineEntry { level, collapsed });
            }
        }
        if let Some(hidden) = hidden {
            // The summary row/column right after the group carries `collapsed`.
            if last < limit {
                let after = last + 1;
                let entry = map.get(&after).copied().unwrap_or_default();
                let entry = OutlineEntry {
                    collapsed: hidden,
                    ..entry
                };
                if entry == OutlineEntry::default() {
                    map.remove(&after);
                } else {
                    map.insert(after, entry);
                }
            }
            for index in first..=last {
                if columns {
                    self.set_column_hidden_on_sheet(key, index, hidden);
                } else {
                    self.set_row_hidden_on_sheet(key, index, hidden);
                }
            }
        }
        Ok(())
    }

    /// The outline level of a row (`columns == false`) or column on `key`.
    pub fn outline_level(&mut self, key: &str, columns: bool, index: u32) -> Result<u8, String> {
        self.ensure_outline_loaded(key)?;
        let outline = &self.0.xl.outlines[key];
        let map = if columns {
            &outline.cols
        } else {
            &outline.rows
        };
        Ok(map.get(&index).map_or(0, |e| e.level))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_row_and_column_levels_from_sheet_xml() {
        let xml = r#"<worksheet><sheetFormatPr defaultRowHeight="15" outlineLevelRow="2"/><cols><col min="2" max="3" width="9" outlineLevel="1"/><col min="5" max="5" collapsed="1"/></cols><sheetData><row r="1"><c r="A1"/></row><row r="2" outlineLevel="1"/><row outlineLevel="2" hidden="1"/><row r="5" collapsed="1"/><rowBreaks/></sheetData></worksheet>"#;
        let outline = SheetOutline::from_sheet_xml(xml).unwrap();
        let level = |l| OutlineEntry {
            level: l,
            collapsed: false,
        };
        assert_eq!(outline.rows.get(&2), Some(&level(1)));
        assert_eq!(outline.rows.get(&3), Some(&level(2)));
        assert_eq!(
            outline.rows.get(&5),
            Some(&OutlineEntry {
                level: 0,
                collapsed: true
            })
        );
        assert_eq!(outline.rows.len(), 3);
        assert_eq!(outline.cols.get(&2), Some(&level(1)));
        assert_eq!(outline.cols.get(&3), Some(&level(1)));
        assert!(outline.cols.get(&5).unwrap().collapsed);
        assert_eq!(outline.max_row_level(), 2);
        assert!(SheetOutline::from_sheet_xml("<worksheet><sheetData/></worksheet>").is_none());
    }

    #[test]
    fn grouping_sets_levels_hides_and_marks_the_summary_row() {
        let mut vm = Vm::new();
        vm.set_outline_level("sheet1", false, 2, 4, 1, Some(true))
            .unwrap();
        assert_eq!(vm.outline_level("sheet1", false, 3).unwrap(), 1);
        assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![2, 3, 4]);
        assert!(vm.xl.outlines["sheet1"].rows[&5].collapsed);
        vm.set_outline_level("sheet1", false, 2, 4, 0, Some(false))
            .unwrap();
        assert!(vm.xl.outlines["sheet1"].rows.is_empty());
        assert!(vm.hidden_rows_on_sheet("sheet1").is_empty());
        assert!(vm.set_outline_level("sheet1", true, 1, 2, 8, None).is_err());
        assert!(vm.set_outline_level("sheet1", true, 3, 2, 1, None).is_err());
    }
}
