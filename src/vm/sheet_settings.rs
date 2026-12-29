//! Host-API (Python / Rust) setters for sheet- and workbook-level settings
//! openpyxl exposes as plain attributes: page setup, margins, print options,
//! headers and footers, print area / titles, tab colour, sheet visibility and
//! defined names. They write into the same state the VBA `PageSetup`, `Tab`,
//! `Visible` and `Names.Add` paths use, so the `.xlsx` writer needs nothing new.

use super::page_setup::{AddedName, PAGE_SETUP_PROPERTIES};
use super::*;

impl Vm {
    /// Sets one `PageSetup` property (its VBA name, any case: `"Orientation"`,
    /// `"PaperSize"`, `"LeftMargin"`, `"PrintArea"`, ...) on sheet `key`, with
    /// the value in VBA units (margins in points, orientation 1 = portrait /
    /// 2 = landscape, `Zoom = False` to fit to pages).
    pub fn set_page_setup_property(
        &mut self,
        key: &str,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        let property = property.to_ascii_lowercase();
        if !PAGE_SETUP_PROPERTIES.contains(&property.as_str()) {
            return Err(format!("unknown page setup property '{property}'"));
        }
        if !self.0.xl.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        self.page_setup_set(key, &property, value)
    }

    /// The page-setup properties set on `key`, for `restore_page_setup_snapshot`.
    pub fn page_setup_snapshot(&self, key: &str) -> Option<BTreeMap<String, Variant>> {
        self.0.xl.page_setups.get(key).cloned()
    }

    /// Puts back what `page_setup_snapshot` returned.
    pub fn restore_page_setup_snapshot(
        &mut self,
        key: &str,
        snapshot: Option<BTreeMap<String, Variant>>,
    ) {
        match snapshot {
            Some(props) => {
                self.0.xl.page_setups.insert(key.to_string(), props);
            }
            None => {
                self.0.xl.page_setups.remove(key);
            }
        }
    }

    /// The `PageSetup` property set on `key` in this session, else Excel's
    /// default. Values of a loaded file's own page setup are not read back.
    pub fn page_setup_property(&self, key: &str, property: &str) -> Result<Variant, String> {
        self.page_setup_read(key, &property.to_ascii_lowercase())
    }

    /// Sets (`Some("FF0000"` / `"FFFF0000")`) or removes (`None`) the tab
    /// colour of sheet `key`. Returns the stored `AARRGGBB` value.
    pub fn set_tab_color_on_sheet(
        &mut self,
        key: &str,
        color: Option<&str>,
    ) -> Result<Option<String>, String> {
        if !self.0.xl.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        let argb = match color {
            None => None,
            Some(text) => Some(normalize_argb(text)?),
        };
        self.0.xl.tab_colors.insert(key.to_string(), argb.clone());
        Ok(argb)
    }

    /// The tab colour of `key` as `AARRGGBB`: the value set in this session,
    /// else the loaded file's own `<tabColor rgb>`, else `None`.
    pub fn tab_color_on_sheet(&self, key: &str) -> Result<Option<String>, String> {
        if let Some(color) = self.0.xl.tab_colors.get(key) {
            return Ok(color.clone());
        }
        let Some(xml) = self.loaded_sheet_xml(key)? else {
            return Ok(None);
        };
        Ok(reader::extract_raw_element(&xml, "sheetPr")
            .and_then(|pr| reader::extract_raw_element(&pr, "tabColor"))
            .and_then(|tab| xml_attr_value(&tab, "rgb")))
    }

    /// Shows or hides sheet `name` (openpyxl's `ws.sheet_state = "hidden"`).
    /// Like Excel, the last visible sheet and the active sheet can't be hidden.
    pub fn set_sheet_state(&mut self, name: &str, state: SheetState) -> Result<(), String> {
        let key = self.resolve_sheet_key(Some(name))?;
        if state != SheetState::Visible {
            let visible = self
                .0
                .xl
                .sheets
                .keys()
                .filter(|k| {
                    self.0.xl.sheet_states.get(*k).copied().unwrap_or_default()
                        == SheetState::Visible
                })
                .count();
            if self
                .0
                .xl
                .sheet_states
                .get(&key)
                .copied()
                .unwrap_or_default()
                == SheetState::Visible
                && visible == 1
            {
                return Err("a workbook must keep at least one visible sheet".to_string());
            }
            if self.0.active_sheet == key {
                return Err(format!(
                    "cannot hide the active sheet '{name}'; activate another sheet first"
                ));
            }
            self.0.xl.sheet_states.insert(key, state);
        } else {
            self.0.xl.sheet_states.remove(&key);
        }
        Ok(())
    }

    /// Adds or replaces a defined name. `local_sheet` is the sheet key of a
    /// sheet-scoped name, `None` for a workbook name. `refers_to` is the
    /// formula text, with or without its leading `=` (`Sheet1!$A$1:$B$5`).
    pub fn set_defined_name(
        &mut self,
        name: &str,
        local_sheet: Option<&str>,
        refers_to: &str,
    ) -> Result<(), String> {
        let local = match local_sheet {
            Some(sheet) => Some(self.resolve_sheet_key(Some(sheet))?),
            None => None,
        };
        let name = name.trim();
        if name.starts_with("_xlnm.") {
            return Err(format!(
                "'{name}' is a built-in name; use the print area / print titles setters"
            ));
        }
        if refers_to.trim().trim_start_matches('=').is_empty() {
            return Err(format!("defined name '{name}' needs a formula"));
        }
        self.add_defined_name(name, local.clone(), refers_to)?;
        self.0
            .xl
            .removed_names
            .retain(|n| !(n.name.eq_ignore_ascii_case(name) && n.local_sheet == local));
        Ok(())
    }

    /// Removes a defined name added in this session or loaded from the file.
    /// Returns `false` when no such name exists.
    pub fn remove_defined_name(
        &mut self,
        name: &str,
        local_sheet: Option<&str>,
    ) -> Result<bool, String> {
        let local = match local_sheet {
            Some(sheet) => Some(self.resolve_sheet_key(Some(sheet))?),
            None => None,
        };
        let name = name.trim();
        let before = self.0.xl.added_names.len();
        self.0
            .xl
            .added_names
            .retain(|n| !(n.name.eq_ignore_ascii_case(name) && n.local_sheet == local));
        let mut found = self.0.xl.added_names.len() != before;
        if !found {
            found = self.loaded_defined_name_exists(name, local.as_deref())?;
        }
        if found {
            if local.is_none() {
                self.0.named_ranges.remove(&name.to_lowercase());
            }
            if !self
                .0
                .xl
                .removed_names
                .iter()
                .any(|n| n.name.eq_ignore_ascii_case(name) && n.local_sheet == local)
            {
                self.0.xl.removed_names.push(AddedName {
                    name: name.to_string(),
                    local_sheet: local,
                    refers_to: String::new(),
                });
            }
        }
        Ok(found)
    }

    fn loaded_defined_name_exists(&self, name: &str, local: Option<&str>) -> Result<bool, String> {
        let Some(path) = self.0.xl.loaded_workbook_path.as_deref() else {
            return Ok(false);
        };
        let Some(bytes) = reader::read_raw_zip_entry_if_present(path, "xl/workbook.xml")? else {
            return Ok(false);
        };
        let xml = String::from_utf8_lossy(&bytes);
        // `localSheetId` counts the source's `<sheet>` entries in order.
        let local_index = match local {
            None => None,
            Some(key) => {
                let wanted = self
                    .0
                    .xl
                    .worksheet_origins
                    .get(key)
                    .and_then(|origin| origin.original_display_name.as_deref())
                    .unwrap_or(key);
                let names = reader::xlsx_workbook_sheet_names(&xml);
                match names.iter().position(|n| n.eq_ignore_ascii_case(wanted)) {
                    Some(i) => Some(i),
                    None => return Ok(false),
                }
            }
        };
        Ok(reader::xlsx_defined_name_decls(&xml)?
            .iter()
            .any(|decl| decl.name.eq_ignore_ascii_case(name) && decl.local_sheet_id == local_index))
    }

    /// The raw XML of the loaded workbook's part for sheet `key`, if any.
    pub(super) fn loaded_sheet_xml(&self, key: &str) -> Result<Option<String>, String> {
        let Some(path) = self.0.xl.loaded_workbook_path.as_deref() else {
            return Ok(None);
        };
        let Some(part) = self
            .0
            .xl
            .worksheet_origins
            .get(key)
            .and_then(|origin| origin.original_part_name.as_deref())
        else {
            return Ok(None);
        };
        let Some(bytes) = reader::read_raw_zip_entry_if_present(path, part)? else {
            return Ok(None);
        };
        Ok(String::from_utf8(bytes).ok())
    }
}

/// `"F00"`-free colour normalisation: `RRGGBB` / `#RRGGBB` / `AARRGGBB` →
/// uppercase `AARRGGBB` (alpha `FF` when omitted).
fn normalize_argb(text: &str) -> Result<String, String> {
    let hex = text.trim().trim_start_matches('#');
    let valid = (hex.len() == 6 || hex.len() == 8) && hex.chars().all(|c| c.is_ascii_hexdigit());
    if !valid {
        return Err(format!(
            "invalid colour '{text}': use RRGGBB or AARRGGBB hex, e.g. 'FF0000'"
        ));
    }
    let hex = hex.to_ascii_uppercase();
    Ok(if hex.len() == 6 {
        format!("FF{hex}")
    } else {
        hex
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn colours_normalise_to_argb() {
        assert_eq!(normalize_argb("ff0000").unwrap(), "FFFF0000");
        assert_eq!(normalize_argb("#00ff00").unwrap(), "FF00FF00");
        assert_eq!(normalize_argb("80112233").unwrap(), "80112233");
        assert!(normalize_argb("red").is_err());
        assert!(normalize_argb("12345").is_err());
    }

    #[test]
    fn hiding_the_last_visible_or_active_sheet_is_rejected() {
        let mut vm = Vm::new();
        assert!(vm.set_sheet_state("Sheet1", SheetState::Hidden).is_err());
        vm.ensure_sheet_at("Other", None);
        vm.active_sheet = "other".to_string();
        // "Other" is now active; Sheet1 can be hidden, Other can't.
        vm.set_sheet_state("Sheet1", SheetState::VeryHidden)
            .unwrap();
        assert_eq!(vm.sheet_state("Sheet1").unwrap(), SheetState::VeryHidden);
        assert!(vm.set_sheet_state("Other", SheetState::Hidden).is_err());
        vm.set_sheet_state("Sheet1", SheetState::Visible).unwrap();
        assert_eq!(vm.sheet_state("Sheet1").unwrap(), SheetState::Visible);
    }

    #[test]
    fn defined_names_can_be_added_replaced_and_removed() {
        let mut vm = Vm::new();
        vm.set_defined_name("Rate", None, "=Sheet1!$B$1").unwrap();
        vm.set_defined_name("rate", None, "Sheet1!$B$2").unwrap();
        assert_eq!(vm.xl.added_names.len(), 1);
        assert_eq!(vm.xl.added_names[0].refers_to, "Sheet1!$B$2");
        assert!(vm.remove_defined_name("RATE", None).unwrap());
        assert!(vm.xl.added_names.is_empty());
        assert!(!vm.remove_defined_name("Missing", None).unwrap());
        assert!(vm.set_defined_name("_xlnm.Print_Area", None, "A1").is_err());
        assert!(vm.set_defined_name("x", None, "=").is_err());
    }

    #[test]
    fn page_setup_properties_round_trip_and_reject_unknown_names() {
        let mut vm = Vm::new();
        vm.set_page_setup_property("sheet1", "Orientation", &Variant::Integer(2))
            .unwrap();
        assert_eq!(
            vm.page_setup_property("sheet1", "orientation").unwrap(),
            Variant::Integer(2)
        );
        assert!(
            vm.set_page_setup_property("sheet1", "Bogus", &Variant::Integer(1))
                .is_err()
        );
        assert!(
            vm.set_page_setup_property("nosuch", "Zoom", &Variant::Integer(50))
                .is_err()
        );
    }
}
