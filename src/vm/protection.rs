//! Sheet and workbook protection as saved in the file: `<sheetProtection>` in
//! a worksheet and `<workbookProtection>` in `workbook.xml` (openpyxl's
//! `ws.protection` and `wb.security`). This is the file-level setting Excel
//! enforces in its UI; it is separate from `protected_sheets`, which models a
//! macro's `.Protect` blocking that macro's own writes.

use super::*;

/// The actions a protected sheet can still allow, as `(api name, XML
/// attribute, schema default)`. In the XML an attribute of `1` means the
/// action is *locked*; the schema default applies when it is absent.
pub(crate) const SHEET_PROTECTION_ACTIONS: &[(&str, &str, bool)] = &[
    ("edit_objects", "objects", false),
    ("edit_scenarios", "scenarios", false),
    ("format_cells", "formatCells", true),
    ("format_columns", "formatColumns", true),
    ("format_rows", "formatRows", true),
    ("insert_columns", "insertColumns", true),
    ("insert_rows", "insertRows", true),
    ("insert_hyperlinks", "insertHyperlinks", true),
    ("delete_columns", "deleteColumns", true),
    ("delete_rows", "deleteRows", true),
    ("select_locked_cells", "selectLockedCells", false),
    ("sort", "sort", true),
    ("auto_filter", "autoFilter", true),
    ("pivot_tables", "pivotTables", true),
    ("select_unlocked_cells", "selectUnlockedCells", false),
];

/// What Excel allows when a sheet is protected with its default dialog:
/// selecting cells only (objects and scenarios are locked).
pub const DEFAULT_SHEET_ALLOW: &[&str] = &["select_locked_cells", "select_unlocked_cells"];

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SheetProtectionSpec {
    /// Excel's legacy 16-bit password hash as 4 hex digits (`"CC1A"`).
    pub password_hash: Option<String>,
    /// API names from `SHEET_PROTECTION_ACTIONS` the protected sheet allows.
    pub allow: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct WorkbookProtectionSpec {
    pub password_hash: Option<String>,
    /// Sheets can't be added, deleted, moved, renamed, hidden or unhidden.
    pub lock_structure: bool,
    /// Window size and position are locked.
    pub lock_windows: bool,
}

/// Excel's legacy password hash (ECMA-376 Part 4, 14.7.1), the value
/// `password="..."` holds; the same algorithm openpyxl's `hash_password` uses.
pub fn legacy_password_hash(password: &str) -> String {
    let mut hash: u32 = 0;
    let mut len: u32 = 0;
    for (i, ch) in password.chars().enumerate() {
        len += 1;
        let value = (ch as u32) << (i + 1);
        let rotated = value >> 15;
        hash ^= (value & 0x7fff) | rotated;
    }
    hash ^= len;
    hash ^= 0xCE4B;
    format!("{:X}", hash & 0xffff)
}

fn valid_hash(hash: &str) -> bool {
    (1..=4).contains(&hash.len()) && hash.chars().all(|c| c.is_ascii_hexdigit())
}

impl SheetProtectionSpec {
    /// Builds a spec from a password (hashed here) or an existing hash, and
    /// the allowed actions. Rejects unknown action names.
    pub fn new(
        password: Option<&str>,
        password_hash: Option<&str>,
        allow: &[&str],
    ) -> Result<Self, String> {
        for name in allow {
            if !SHEET_PROTECTION_ACTIONS.iter().any(|(n, ..)| n == name) {
                let known: Vec<&str> = SHEET_PROTECTION_ACTIONS.iter().map(|(n, ..)| *n).collect();
                return Err(format!(
                    "unknown sheet protection action '{name}'; use one of {}",
                    known.join(", ")
                ));
            }
        }
        Ok(SheetProtectionSpec {
            password_hash: hash_from(password, password_hash)?,
            // Canonical (schema) order, without duplicates.
            allow: SHEET_PROTECTION_ACTIONS
                .iter()
                .filter(|(n, ..)| allow.contains(n))
                .map(|(n, ..)| n.to_string())
                .collect(),
        })
    }

    pub(crate) fn to_xml(&self) -> String {
        let mut out = String::from("<sheetProtection");
        if let Some(hash) = &self.password_hash {
            out.push_str(&format!(" password=\"{hash}\""));
        }
        out.push_str(" sheet=\"1\"");
        for (name, attr, default_locked) in SHEET_PROTECTION_ACTIONS {
            let locked = !self.allow.iter().any(|a| a == name);
            if locked != *default_locked {
                out.push_str(&format!(" {attr}=\"{}\"", u8::from(locked)));
            }
        }
        out.push_str("/>");
        out
    }

    /// Reads a source `<sheetProtection>`; `None` when it doesn't protect the
    /// sheet (`sheet` absent or `0`).
    pub(crate) fn from_xml(xml: &str) -> Option<Self> {
        if !xml_flag(xml, "sheet", false) {
            return None;
        }
        let allow = SHEET_PROTECTION_ACTIONS
            .iter()
            .filter(|(_, attr, default_locked)| !xml_flag(xml, attr, *default_locked))
            .map(|(name, ..)| name.to_string())
            .collect();
        Some(SheetProtectionSpec {
            password_hash: xml_attr_value(xml, "password").filter(|h| !h.is_empty()),
            allow,
        })
    }
}

impl WorkbookProtectionSpec {
    pub fn new(
        password: Option<&str>,
        password_hash: Option<&str>,
        lock_structure: bool,
        lock_windows: bool,
    ) -> Result<Self, String> {
        Ok(WorkbookProtectionSpec {
            password_hash: hash_from(password, password_hash)?,
            lock_structure,
            lock_windows,
        })
    }

    pub(crate) fn to_xml(&self) -> String {
        let mut out = String::from("<workbookProtection");
        if let Some(hash) = &self.password_hash {
            out.push_str(&format!(" workbookPassword=\"{hash}\""));
        }
        if self.lock_structure {
            out.push_str(" lockStructure=\"1\"");
        }
        if self.lock_windows {
            out.push_str(" lockWindows=\"1\"");
        }
        out.push_str("/>");
        out
    }

    pub(crate) fn from_xml(xml: &str) -> Self {
        WorkbookProtectionSpec {
            password_hash: xml_attr_value(xml, "workbookPassword").filter(|h| !h.is_empty()),
            lock_structure: xml_flag(xml, "lockStructure", false),
            lock_windows: xml_flag(xml, "lockWindows", false),
        }
    }
}

fn hash_from(
    password: Option<&str>,
    password_hash: Option<&str>,
) -> Result<Option<String>, String> {
    match (password, password_hash) {
        (Some(_), Some(_)) => Err("give either password or password_hash, not both".to_string()),
        (Some(""), None) | (None, None) => Ok(None),
        (Some(p), None) => Ok(Some(legacy_password_hash(p))),
        (None, Some(h)) if valid_hash(h) => Ok(Some(h.to_ascii_uppercase())),
        (None, Some(h)) => Err(format!(
            "password_hash must be Excel's 4-digit hex hash, got {h:?}"
        )),
    }
}

fn xml_flag(xml: &str, attr: &str, default: bool) -> bool {
    match xml_attr_value(xml, attr).as_deref() {
        Some("1") | Some("true") => true,
        Some("0") | Some("false") => false,
        _ => default,
    }
}

impl Vm {
    /// Protects (`Some`) or unprotects (`None`) sheet `key` in the saved file.
    pub fn set_sheet_protection(
        &mut self,
        key: &str,
        spec: Option<SheetProtectionSpec>,
    ) -> Result<(), String> {
        if !self.0.xl.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        self.0.xl.sheet_protections.insert(key.to_string(), spec);
        Ok(())
    }

    /// The protection sheet `key` will be saved with: set in this session,
    /// else the loaded file's own `<sheetProtection>`, else `None`.
    pub fn sheet_protection(&self, key: &str) -> Result<Option<SheetProtectionSpec>, String> {
        if let Some(spec) = self.0.xl.sheet_protections.get(key) {
            return Ok(spec.clone());
        }
        let Some(xml) = self.loaded_sheet_xml(key)? else {
            return Ok(None);
        };
        Ok(reader::extract_raw_element(&xml, "sheetProtection")
            .and_then(|el| SheetProtectionSpec::from_xml(&el)))
    }

    /// Protects (`Some`) or unprotects (`None`) the workbook structure.
    pub fn set_workbook_protection(&mut self, spec: Option<WorkbookProtectionSpec>) {
        self.0.xl.workbook_protection = Some(spec);
    }

    /// The workbook protection that will be saved: set in this session, else
    /// the loaded file's `<workbookProtection>`, else `None`.
    pub fn workbook_protection(&self) -> Result<Option<WorkbookProtectionSpec>, String> {
        if let Some(spec) = &self.0.xl.workbook_protection {
            return Ok(spec.clone());
        }
        let Some(path) = self.0.xl.loaded_workbook_path.as_deref() else {
            return Ok(None);
        };
        let Some(bytes) = reader::read_raw_zip_entry_if_present(path, "xl/workbook.xml")? else {
            return Ok(None);
        };
        let xml = String::from_utf8_lossy(&bytes);
        Ok(reader::extract_raw_element(&xml, "workbookProtection")
            .map(|el| WorkbookProtectionSpec::from_xml(&el)))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn password_hash_matches_excel_and_openpyxl() {
        // Values written by openpyxl 3.1.5 for the same passwords.
        assert_eq!(legacy_password_hash("abc"), "CC1A");
        assert_eq!(legacy_password_hash("x"), "CEBA");
        assert_eq!(legacy_password_hash(""), "CE4B");
    }

    #[test]
    fn sheet_protection_xml_round_trips() {
        let spec = SheetProtectionSpec::new(
            Some("abc"),
            None,
            &["select_locked_cells", "select_unlocked_cells", "sort"],
        )
        .unwrap();
        let xml = spec.to_xml();
        assert_eq!(
            xml,
            "<sheetProtection password=\"CC1A\" sheet=\"1\" objects=\"1\" scenarios=\"1\" sort=\"0\"/>"
        );
        assert_eq!(SheetProtectionSpec::from_xml(&xml), Some(spec));
        assert_eq!(
            SheetProtectionSpec::from_xml("<sheetProtection sheet=\"0\"/>"),
            None
        );
        assert!(SheetProtectionSpec::new(None, None, &["fly"]).is_err());
        assert!(SheetProtectionSpec::new(Some("a"), Some("CC1A"), &[]).is_err());
        assert!(SheetProtectionSpec::new(None, Some("xyz"), &[]).is_err());
    }

    #[test]
    fn workbook_protection_xml_round_trips() {
        let spec = WorkbookProtectionSpec::new(Some("x"), None, true, false).unwrap();
        let xml = spec.to_xml();
        assert_eq!(
            xml,
            "<workbookProtection workbookPassword=\"CEBA\" lockStructure=\"1\"/>"
        );
        assert_eq!(WorkbookProtectionSpec::from_xml(&xml), spec);
    }
}
