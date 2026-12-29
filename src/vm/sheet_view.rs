//! Sheet view options (zoom, gridlines, headings, right-to-left, zero
//! values) and manual page breaks — openpyxl's `ws.sheet_view` and
//! `ws.row_breaks` / `ws.col_breaks`.

use super::*;

/// `(API name, <sheetView> attribute, is a percentage)`.
pub const SHEET_VIEW_OPTIONS: &[(&str, &str)] = &[
    ("zoom", "zoomScale"),
    ("show_grid_lines", "showGridLines"),
    ("show_headers", "showRowColHeaders"),
    ("show_zeros", "showZeros"),
    ("right_to_left", "rightToLeft"),
];

/// Excel's defaults for the options above.
fn default_view_value(attr: &str) -> &'static str {
    match attr {
        "zoomScale" => "100",
        "rightToLeft" => "0",
        _ => "1",
    }
}

/// A sheet's manual page breaks: a break *after* each listed row / column.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct PageBreaks {
    pub rows: BTreeSet<u32>,
    pub cols: BTreeSet<u32>,
}

impl PageBreaks {
    fn from_sheet_xml(xml: &str) -> PageBreaks {
        let ids = |tag: &str| -> BTreeSet<u32> {
            reader::extract_raw_element(xml, tag)
                .map(|el| {
                    el.split("<brk")
                        .skip(1)
                        .filter_map(|b| xml_attr_value(&format!("<brk{b}"), "id"))
                        .filter_map(|id| id.parse().ok())
                        .filter(|&id| id > 0)
                        .collect()
                })
                .unwrap_or_default()
        };
        PageBreaks {
            rows: ids("rowBreaks"),
            cols: ids("colBreaks"),
        }
    }

    /// `<rowBreaks>` / `<colBreaks>`, `None` when there are no breaks.
    pub(crate) fn to_xml(&self, columns: bool) -> Option<String> {
        let (set, tag, max) = if columns {
            (&self.cols, "colBreaks", 1_048_575)
        } else {
            (&self.rows, "rowBreaks", 16_383)
        };
        if set.is_empty() {
            return None;
        }
        let mut out = format!(
            "<{tag} count=\"{n}\" manualBreakCount=\"{n}\">",
            n = set.len()
        );
        for id in set {
            out.push_str(&format!("<brk id=\"{id}\" max=\"{max}\" man=\"1\"/>"));
        }
        out.push_str(&format!("</{tag}>"));
        Some(out)
    }
}

/// `sheet_views` with the first `<sheetView>`'s attributes set from `edits`.
pub(crate) fn sheet_views_with(
    sheet_views: Option<&str>,
    edits: &BTreeMap<String, String>,
) -> String {
    let source =
        sheet_views.unwrap_or("<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>");
    let Some(at) = source
        .match_indices("<sheetView")
        .map(|(i, _)| i)
        .find(|&i| {
            matches!(
                source.as_bytes().get(i + "<sheetView".len()),
                Some(b' ' | b'>' | b'/' | b'\n' | b'\t' | b'\r')
            )
        })
    else {
        return source.to_string();
    };
    let mut tail = source[at..].to_string();
    for (attr, value) in edits {
        tail = super::page_setup::set_attr(&tail, attr, value);
    }
    format!("{}{}", &source[..at], tail)
}

impl Vm {
    /// Sets a sheet view option (`SHEET_VIEW_OPTIONS` API name) on `key`.
    /// `zoom` takes 10-400; the others take `true` / `false`.
    pub fn set_sheet_view_option(
        &mut self,
        key: &str,
        name: &str,
        value: &Variant,
    ) -> Result<(), String> {
        let Some((_, attr)) = SHEET_VIEW_OPTIONS.iter().find(|(api, _)| *api == name) else {
            return Err(format!("unknown sheet view option '{name}'"));
        };
        if !self.0.xl.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        let text = if *attr == "zoomScale" {
            let n = to_i64_rounded(value)?;
            if !(10..=400).contains(&n) {
                return Err(format!("zoom must be 10 to 400, got {n}"));
            }
            n.to_string()
        } else {
            (if is_truthy(value) { "1" } else { "0" }).to_string()
        };
        self.0
            .xl
            .sheet_view_edits
            .entry(key.to_string())
            .or_default()
            .insert(attr.to_string(), text);
        Ok(())
    }

    /// The sheet view options of `key`: set here, else the loaded file's
    /// first `<sheetView>`, else Excel's defaults. `(API name, value)` with
    /// the zoom as text digits and the flags as `"1"` / `"0"`.
    pub fn sheet_view_options(&self, key: &str) -> Result<Vec<(&'static str, String)>, String> {
        let source = self
            .loaded_sheet_xml(key)?
            .and_then(|xml| reader::extract_raw_element(&xml, "sheetViews"))
            .and_then(|views| reader::extract_raw_element(&views, "sheetView"));
        let edits = self.0.xl.sheet_view_edits.get(key);
        Ok(SHEET_VIEW_OPTIONS
            .iter()
            .map(|(api, attr)| {
                let value = edits
                    .and_then(|e| e.get(*attr).cloned())
                    .or_else(|| source.as_deref().and_then(|v| xml_attr_value(v, attr)))
                    .map(|v| match v.as_str() {
                        "true" => "1".to_string(),
                        "false" => "0".to_string(),
                        _ => v,
                    })
                    .unwrap_or_else(|| default_view_value(attr).to_string());
                (*api, value)
            })
            .collect())
    }

    fn ensure_page_breaks_loaded(&mut self, key: &str) -> Result<(), String> {
        if self.0.xl.page_breaks.contains_key(key) {
            return Ok(());
        }
        let breaks = self
            .loaded_sheet_xml(key)?
            .map(|xml| PageBreaks::from_sheet_xml(&xml))
            .unwrap_or_default();
        self.0.xl.page_breaks.insert(key.to_string(), breaks);
        Ok(())
    }

    /// Adds (`add`) or removes a manual page break after row / column
    /// `index` on `key`.
    pub fn set_page_break(
        &mut self,
        key: &str,
        columns: bool,
        index: u32,
        add: bool,
    ) -> Result<(), String> {
        let limit = if columns { 16_383 } else { 1_048_575 };
        if index == 0 || index > limit {
            return Err(format!(
                "a page break goes after {} 1 to {limit}, got {index}",
                if columns { "column" } else { "row" }
            ));
        }
        if !self.0.xl.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        self.ensure_page_breaks_loaded(key)?;
        let breaks = self.0.xl.page_breaks.get_mut(key).expect("loaded above");
        let set = if columns {
            &mut breaks.cols
        } else {
            &mut breaks.rows
        };
        if add {
            set.insert(index);
        } else {
            set.remove(&index);
        }
        Ok(())
    }

    /// The manual page breaks of `key` (set here, else the loaded file's).
    pub fn page_breaks_on_sheet(&mut self, key: &str) -> Result<PageBreaks, String> {
        self.ensure_page_breaks_loaded(key)?;
        Ok(self.0.xl.page_breaks[key].clone())
    }

    /// Shifts page breaks this session holds for a row/column insert/delete.
    /// A loaded sheet's untouched breaks are left to the source, as before.
    pub(super) fn shift_page_breaks_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        let Some(breaks) = self.0.xl.page_breaks.get_mut(key) else {
            return;
        };
        let set = match axis {
            formula::RefAxis::Row => &mut breaks.rows,
            formula::RefAxis::Col => &mut breaks.cols,
        };
        *set = set
            .iter()
            .filter_map(|&i| match formula::shift_cell_coord(i, edit) {
                formula::CellShift::Unchanged => Some(i),
                formula::CellShift::Deleted => None,
                formula::CellShift::Moved(n) => Some(n),
            })
            .collect();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sheet_view_attributes_are_set_on_the_first_sheet_view() {
        let mut edits = BTreeMap::new();
        edits.insert("zoomScale".to_string(), "85".to_string());
        edits.insert("showGridLines".to_string(), "0".to_string());
        assert_eq!(
            sheet_views_with(None, &edits),
            "<sheetViews><sheetView workbookViewId=\"0\" showGridLines=\"0\" zoomScale=\"85\"/></sheetViews>"
        );
        let source = "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"120\" workbookViewId=\"0\"><pane ySplit=\"1\"/></sheetView></sheetViews>";
        assert_eq!(
            sheet_views_with(Some(source), &edits),
            "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\" showGridLines=\"0\"><pane ySplit=\"1\"/></sheetView></sheetViews>"
        );
    }

    #[test]
    fn page_breaks_round_trip_and_validate() {
        let xml = "<worksheet><rowBreaks count=\"2\" manualBreakCount=\"2\"><brk id=\"10\" max=\"16383\" man=\"1\"/><brk id=\"20\" max=\"16383\" man=\"1\"/></rowBreaks></worksheet>";
        let breaks = PageBreaks::from_sheet_xml(xml);
        assert_eq!(
            breaks.rows.iter().copied().collect::<Vec<_>>(),
            vec![10, 20]
        );
        assert!(breaks.cols.is_empty() && breaks.to_xml(true).is_none());
        assert_eq!(
            breaks.to_xml(false).unwrap(),
            "<rowBreaks count=\"2\" manualBreakCount=\"2\"><brk id=\"10\" max=\"16383\" man=\"1\"/><brk id=\"20\" max=\"16383\" man=\"1\"/></rowBreaks>"
        );
        let mut vm = Vm::new();
        vm.set_page_break("sheet1", false, 5, true).unwrap();
        vm.set_page_break("sheet1", true, 3, true).unwrap();
        assert!(vm.set_page_break("sheet1", false, 0, true).is_err());
        let breaks = vm.page_breaks_on_sheet("sheet1").unwrap();
        assert!(breaks.rows.contains(&5) && breaks.cols.contains(&3));
        vm.set_page_break("sheet1", false, 5, false).unwrap();
        assert!(vm.page_breaks_on_sheet("sheet1").unwrap().rows.is_empty());
    }

    #[test]
    fn sheet_view_options_validate_and_read_back() {
        let mut vm = Vm::new();
        vm.set_sheet_view_option("sheet1", "zoom", &Variant::Integer(85))
            .unwrap();
        vm.set_sheet_view_option("sheet1", "show_grid_lines", &Variant::Boolean(false))
            .unwrap();
        assert!(
            vm.set_sheet_view_option("sheet1", "zoom", &Variant::Integer(5))
                .is_err()
        );
        assert!(
            vm.set_sheet_view_option("sheet1", "fly", &Variant::Integer(1))
                .is_err()
        );
        let options = vm.sheet_view_options("sheet1").unwrap();
        assert!(options.contains(&("zoom", "85".to_string())));
        assert!(options.contains(&("show_grid_lines", "0".to_string())));
        assert!(options.contains(&("right_to_left", "0".to_string())));
    }
}
