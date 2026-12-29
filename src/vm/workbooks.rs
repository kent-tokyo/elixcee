//! Other workbooks a macro can open: only the ones the host passed in
//! (`Vm::add_host_workbook_file`, CLI `--workbook`, Python
//! `Vm.add_workbook`). `Workbooks.Open` never touches the file system; it
//! finds a host workbook by file name, and anything else stays a
//! `SECURITY: blocked external VBA effect` error.
//!
//! A host workbook's sheets live in `ExcelState::sheets` like any other sheet, under
//! keys `HOST_KEY_PREFIX` + workbook name + `]` + sheet name, so ranges,
//! `Copy`, `End(xlUp)` and the rest work across workbooks unchanged. They
//! are not in `Vm::sheet_order` (ThisWorkbook's tabs) and are never saved:
//! changes made to a host workbook stay in memory.

use super::*;
use crate::CellMap;

/// Start of every host-workbook sheet key. Excel forbids `[` in sheet
/// names, so no ThisWorkbook sheet key can collide with one.
pub(crate) const HOST_KEY_PREFIX: char = '[';

/// Marks a string that already is an internal sheet key (see
/// `Vm::sheet_key_expr`), so sheet resolution uses it as is instead of
/// looking the name up in the active workbook.
pub(crate) const SHEET_KEY_MARK: char = '\u{E001}';

/// One sheet of a host workbook: its name and cell values.
pub type HostSheet = (String, HashMap<(u32, u32), Variant>);

/// One workbook the host made available to `Workbooks.Open`.
#[derive(Debug, Clone)]
pub(crate) struct HostWorkbook {
    /// File name as the host gave it, e.g. `data.xlsx`.
    pub(crate) name: String,
    /// Internal sheet keys in tab order.
    pub(crate) sheet_keys: Vec<String>,
    /// Whether the macro sees it in `Workbooks` right now.
    pub(crate) open: bool,
    /// The workbook's own active sheet, restored when it is activated again.
    pub(crate) active_sheet: String,
}

/// The workbook a sheet lookup is scoped to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum WorkbookScope {
    This,
    Host(usize),
}

fn host_prefix(name: &str) -> String {
    format!("{}{}]", HOST_KEY_PREFIX, name.to_lowercase())
}

/// The file name in a path written with either separator.
fn file_name_of(path: &str) -> &str {
    path.rsplit(['/', '\\']).next().unwrap_or(path)
}

fn names_match(candidate: &str, requested: &str) -> bool {
    let candidate = candidate.to_lowercase();
    let requested = requested.to_lowercase();
    candidate == requested
        || candidate
            .rsplit_once('.')
            .is_some_and(|(stem, _)| stem == requested)
}

impl Vm {
    /// `ThisWorkbook.Name` / `.Path` / `.FullName`. Path is the folder of the
    /// file given to `--file` / `load_workbook` (absolute), or `""` when no
    /// file was loaded, like an unsaved workbook in Excel.
    pub(crate) fn workbook_property(&self, field: &str) -> Result<Variant, String> {
        let path = self.0.xl.loaded_workbook_path.as_deref().map(|path| {
            std::fs::canonicalize(path).unwrap_or_else(|_| std::path::PathBuf::from(path))
        });
        let name = self.0.xl.loaded_workbook_name.clone().unwrap_or_default();
        match field {
            "name" => Ok(Variant::Str(name.into())),
            "path" => Ok(Variant::Str(
                (path
                    .as_ref()
                    .and_then(|path| path.parent())
                    .map(|dir| dir.display().to_string())
                    .unwrap_or_default())
                .into(),
            )),
            "fullname" => Ok(Variant::Str(
                path.map(|path| path.display().to_string())
                    .unwrap_or(name)
                    .into(),
            )),
            "pathseparator" => Ok(Variant::Str(std::path::MAIN_SEPARATOR.to_string().into())),
            _ => Err(format!("Workbook property '{}' is not implemented", field)),
        }
    }

    /// Make the workbook at `path` available to the macro as
    /// `Workbooks("<file name>")` and `Workbooks.Open(".../<file name>")`.
    /// Only cell values are loaded (a formula cell keeps its cached value).
    /// Returns the workbook's name. Nothing is ever written back to `path`.
    pub fn add_host_workbook_file(&mut self, path: &str) -> Result<String, String> {
        let name = file_name_of(path).to_string();
        let mut source = Vm::new();
        source.load_workbook_file(path)?;
        let sheets = source
            .xl
            .sheet_order
            .iter()
            .map(|key| {
                let cells = source
                    .xl
                    .sheets
                    .get(key)
                    .map(|cells| {
                        cells
                            .iter()
                            .filter(|(_, c)| !matches!(c.value, Variant::Empty))
                            .map(|(&pos, c)| (pos, c.value.clone()))
                            .collect()
                    })
                    .unwrap_or_default();
                (source.sheet_display_name(key), cells)
            })
            .collect();
        self.add_host_workbook(&name, sheets)?;
        Ok(name)
    }

    /// `add_host_workbook_file` from values already in memory: one
    /// `(sheet name, cells)` pair per sheet, in tab order.
    pub fn add_host_workbook(&mut self, name: &str, sheets: Vec<HostSheet>) -> Result<(), String> {
        if name.is_empty() || name.contains([']', '[']) {
            return Err(format!("invalid workbook name '{}'", name));
        }
        if sheets.is_empty() {
            return Err("workbook has no sheets".to_string());
        }
        if self
            .0
            .xl
            .loaded_workbook_name
            .as_deref()
            .is_some_and(|n| n.eq_ignore_ascii_case(name))
            || self
                .0
                .xl
                .host_workbooks
                .iter()
                .any(|wb| wb.name.eq_ignore_ascii_case(name))
        {
            return Err(format!("a workbook named '{}' is already loaded", name));
        }
        let prefix = host_prefix(name);
        let mut sheet_keys = Vec::with_capacity(sheets.len());
        for (sheet_name, cells) in sheets {
            let key = format!("{}{}", prefix, sheet_name.to_lowercase());
            if sheet_keys.contains(&key) {
                return Err(format!("duplicate sheet '{}' in '{}'", sheet_name, name));
            }
            self.0.xl.sheets.insert(
                key.clone(),
                cells
                    .into_iter()
                    .map(|(pos, value)| {
                        (
                            pos,
                            CellContent {
                                value,
                                formula: None,
                            },
                        )
                    })
                    .collect(),
            );
            self.0.xl.worksheet_origins.insert(
                key.clone(),
                WorksheetOrigin {
                    original_display_name: Some(sheet_name),
                    ..Default::default()
                },
            );
            sheet_keys.push(key);
        }
        self.check_cell_budget()?;
        self.0.xl.host_workbooks.push(HostWorkbook {
            name: name.to_string(),
            active_sheet: sheet_keys[0].clone(),
            sheet_keys,
            open: true,
        });
        Ok(())
    }

    /// Names of the host workbooks, in the order they were added.
    pub fn host_workbook_names(&self) -> Vec<String> {
        self.0
            .xl
            .host_workbooks
            .iter()
            .map(|wb| wb.name.clone())
            .collect()
    }

    /// Cell values of one host workbook sheet (after a run, including what
    /// the macro wrote there), or `None` when there is no such sheet.
    pub fn host_workbook_cells(&self, workbook: &str, sheet: &str) -> Option<&CellMap> {
        let wb = self
            .0
            .xl
            .host_workbooks
            .iter()
            .find(|wb| wb.name.eq_ignore_ascii_case(workbook))?;
        let key = format!("{}{}", host_prefix(&wb.name), sheet.to_lowercase());
        if !wb.sheet_keys.contains(&key) {
            return None;
        }
        self.0.xl.sheets.get(&key)
    }

    /// The host workbook a sheet key belongs to.
    pub(crate) fn host_of_key(&self, key: &str) -> Option<usize> {
        if !key.starts_with(HOST_KEY_PREFIX) {
            return None;
        }
        self.0
            .xl
            .host_workbooks
            .iter()
            .position(|wb| wb.sheet_keys.iter().any(|k| k == key))
    }

    pub(crate) fn active_scope(&self) -> WorkbookScope {
        match self.host_of_key(&self.0.active_sheet) {
            Some(index) => WorkbookScope::Host(index),
            None => WorkbookScope::This,
        }
    }

    /// An expression that resolves to exactly this sheet key, whatever
    /// workbook is active.
    pub(crate) fn sheet_key_expr(key: &str) -> Expr {
        Expr::Str(format!("{}{}", SHEET_KEY_MARK, key))
    }

    /// Resolve a sheet name or 1-based index inside one workbook.
    pub(crate) fn resolve_sheet_in_scope(
        &mut self,
        scope: WorkbookScope,
        value: Variant,
    ) -> Result<(String, String), String> {
        let WorkbookScope::Host(index) = scope else {
            return self.resolve_this_sheet_value(value);
        };
        let wb = &self.0.xl.host_workbooks[index];
        let value = match value {
            Variant::Float(f) if f.fract() == 0.0 => Variant::Integer(f as i64),
            other => other,
        };
        let key = match &value {
            Variant::Integer(n) => {
                let found = usize::try_from(*n - 1)
                    .ok()
                    .and_then(|i| wb.sheet_keys.get(i))
                    .cloned();
                match found {
                    Some(key) => key,
                    None => {
                        return Err(format!("Sheet index {} not found in '{}'", n, wb.name));
                    }
                }
            }
            other => {
                let display = vba_to_str(other);
                let key = format!("{}{}", host_prefix(&wb.name), display.to_lowercase());
                if !wb.sheet_keys.contains(&key) {
                    let available: Vec<String> = wb
                        .sheet_keys
                        .iter()
                        .map(|k| self.sheet_display_name(k))
                        .collect();
                    let evidence = ResolutionEvidence {
                        expression: format!("Worksheets(\"{}\")", display),
                        requested: display.clone(),
                        suggested: closest_match(&display, &available),
                        available,
                    };
                    self.0.vba.last_resolution_failure =
                        Some(ResolutionFailureKind::WorksheetNotFound(evidence));
                    return Err(format!("Sheet '{}' not found in '{}'", display, wb.name));
                }
                key
            }
        };
        let display = self.sheet_display_name(&key);
        Ok((key, display))
    }

    /// The workbook `Workbooks(x)` names: ThisWorkbook, or an open host
    /// workbook by name (with or without extension) or 1-based index.
    pub(crate) fn workbook_by_item(&mut self, requested: &Variant) -> Result<ObjectRef, String> {
        let requested = match requested {
            Variant::Float(f) if f.fract() == 0.0 => Variant::Integer(*f as i64),
            other => other.clone(),
        };
        if let Variant::Integer(n) = requested {
            if n == 1 {
                return Ok(ObjectRef::Workbook);
            }
            let open: Vec<usize> = (0..self.0.xl.host_workbooks.len())
                .filter(|&i| self.0.xl.host_workbooks[i].open)
                .collect();
            return usize::try_from(n - 2)
                .ok()
                .and_then(|i| open.get(i))
                .map(|&i| ObjectRef::HostWorkbook(i))
                .ok_or_else(|| "Subscript out of range".to_string());
        }
        let name = vba_to_str(&requested);
        if self.workbook_matches(&requested)
            || self
                .0
                .xl
                .loaded_workbook_name
                .as_deref()
                .is_some_and(|n| names_match(n, &name))
        {
            return Ok(ObjectRef::Workbook);
        }
        if let Some(index) = self
            .0
            .xl
            .host_workbooks
            .iter()
            .position(|wb| wb.open && names_match(&wb.name, &name))
        {
            return Ok(ObjectRef::HostWorkbook(index));
        }
        let mut available: Vec<String> = self.0.xl.loaded_workbook_name.iter().cloned().collect();
        available.extend(
            self.0
                .xl
                .host_workbooks
                .iter()
                .filter(|wb| wb.open)
                .map(|wb| wb.name.clone()),
        );
        let evidence = ResolutionEvidence {
            expression: format!("Workbooks({})", name),
            requested: name.clone(),
            suggested: closest_match(&name, &available),
            available,
        };
        self.0.vba.last_resolution_failure =
            Some(ResolutionFailureKind::WorkbookNotFound(evidence));
        Err(format!("Workbook '{}' not found", name))
    }

    /// `Workbooks.Open(FileName, ...)`: opens and activates the host
    /// workbook with that file name. Any other file is refused.
    pub(crate) fn workbooks_open(&mut self, args: &[Expr]) -> Result<ObjectRef, String> {
        let filename = args
            .iter()
            .find_map(|arg| match arg {
                Expr::NamedArg { name, value } if name.eq_ignore_ascii_case("filename") => {
                    Some(value.as_ref())
                }
                _ => None,
            })
            .or_else(|| args.first().filter(|a| !matches!(a, Expr::NamedArg { .. })))
            .ok_or_else(|| "Workbooks.Open requires a FileName".to_string())?;
        let path = vba_to_str(&self.eval_expr(filename)?);
        let name = file_name_of(&path).to_string();
        let Some(index) = self
            .0
            .xl
            .host_workbooks
            .iter()
            .position(|wb| wb.name.eq_ignore_ascii_case(&name))
        else {
            self.0.vba.last_runtime_failure =
                Some(RuntimeFailureKind::SecurityBlockedExternalEffect);
            return Err(format!(
                "SECURITY: blocked external VBA effect: Workbooks.Open '{}' (only workbooks the host provides can be opened; pass it with --workbook or Vm.add_workbook)",
                name
            ));
        };
        self.0.xl.host_workbooks[index].open = true;
        self.activate_workbook(ObjectRef::HostWorkbook(index))?;
        Ok(ObjectRef::HostWorkbook(index))
    }

    /// Make a workbook the active one (its own last active sheet).
    pub(crate) fn activate_workbook(&mut self, workbook: ObjectRef) -> Result<(), String> {
        let target = match workbook {
            ObjectRef::HostWorkbook(index) => self.0.xl.host_workbooks[index].active_sheet.clone(),
            ObjectRef::Workbook => match self.active_scope() {
                WorkbookScope::This => return Ok(()),
                WorkbookScope::Host(_) => self
                    .0
                    .xl
                    .this_active_sheet
                    .clone()
                    .filter(|key| self.0.xl.sheets.contains_key(key))
                    .or_else(|| self.0.xl.sheet_order.first().cloned())
                    .ok_or_else(|| "ThisWorkbook has no sheets".to_string())?,
            },
            _ => return Err("Object is not a Workbook".to_string()),
        };
        self.set_active_sheet(&target)
    }

    /// Called whenever the active sheet changes, so switching back to a
    /// workbook lands on the sheet it had active.
    pub(crate) fn note_active_sheet_change(&mut self, from: &str, to: &str) {
        match self.host_of_key(from) {
            Some(index) => self.0.xl.host_workbooks[index].active_sheet = from.to_string(),
            None => {
                if self.host_of_key(to).is_some() {
                    self.0.xl.this_active_sheet = Some(from.to_string());
                }
            }
        }
    }

    /// `wb.Close [SaveChanges]`: the workbook leaves `Workbooks`; if it was
    /// active, ThisWorkbook becomes active again. Saving is refused.
    pub(crate) fn close_workbook(
        &mut self,
        workbook: ObjectRef,
        args: &[Expr],
    ) -> Result<(), String> {
        let save = match args.iter().find_map(|arg| match arg {
            Expr::NamedArg { name, value } if name.eq_ignore_ascii_case("savechanges") => {
                Some(value.as_ref())
            }
            _ => None,
        }) {
            Some(value) => is_truthy(&self.eval_expr(value)?),
            None => match args.first() {
                Some(arg) if !matches!(arg, Expr::NamedArg { .. } | Expr::OmittedArg) => {
                    is_truthy(&self.eval_expr(arg)?)
                }
                _ => false,
            },
        };
        if save {
            self.0.vba.last_runtime_failure =
                Some(RuntimeFailureKind::SecurityBlockedExternalEffect);
            return Err(
                "SECURITY: blocked external VBA effect: Close SaveChanges:=True (workbooks are never written back)"
                    .to_string(),
            );
        }
        match workbook {
            ObjectRef::HostWorkbook(index) => {
                if self.active_scope() == WorkbookScope::Host(index) {
                    self.activate_workbook(ObjectRef::Workbook)?;
                }
                self.0.xl.host_workbooks[index].open = false;
                Ok(())
            }
            ObjectRef::Workbook => {
                self.0.vba.last_runtime_failure =
                    Some(RuntimeFailureKind::SecurityBlockedExternalEffect);
                Err("SECURITY: blocked external VBA effect: ThisWorkbook.Close".to_string())
            }
            _ => Err("Object is not a Workbook".to_string()),
        }
    }

    /// After a run, ThisWorkbook is active again so results and saves refer
    /// to it.
    pub(crate) fn return_to_this_workbook(&mut self) {
        if self.active_scope() != WorkbookScope::This {
            let _ = self.activate_workbook(ObjectRef::Workbook);
        }
    }

    /// `Workbooks.Count`: ThisWorkbook plus the open host workbooks.
    pub(crate) fn workbooks_count(&self) -> i64 {
        1 + self.0.xl.host_workbooks.iter().filter(|wb| wb.open).count() as i64
    }

    /// `Name` / `FullName` / `Path` / `Worksheets.Count` of a host workbook.
    pub(crate) fn host_workbook_property(
        &self,
        index: usize,
        field: &str,
    ) -> Result<Variant, String> {
        let wb = &self.0.xl.host_workbooks[index];
        match field {
            "name" | "fullname" => Ok(Variant::Str(wb.name.clone().into())),
            "path" => Ok(Variant::Str(String::new().into())),
            "pathseparator" => Ok(Variant::Str(std::path::MAIN_SEPARATOR.to_string().into())),
            _ => Err(format!("Workbook property '{}' is not implemented", field)),
        }
    }

    pub(crate) fn host_workbook_sheet_count(&self, index: usize) -> i64 {
        self.0.xl.host_workbooks[index].sheet_keys.len() as i64
    }

    /// A `Workbook` method used as a statement: `Close`, `Activate`, and the
    /// refused `Save`/`SaveAs`/`SaveCopyAs`.
    pub(crate) fn workbook_method(
        &mut self,
        workbook: ObjectRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        match method {
            "close" => self.close_workbook(workbook, args),
            "activate" => self.activate_workbook(workbook),
            "save" | "saveas" | "savecopyas" => {
                self.0.vba.last_runtime_failure =
                    Some(RuntimeFailureKind::SecurityBlockedExternalEffect);
                Err(format!(
                    "SECURITY: blocked external VBA effect: Workbook.{} (workbooks are never written back)",
                    method
                ))
            }
            _ => self.skip_unsupported(&format!("Workbook method '{}' is not modeled", method)),
        }
    }
}

impl Vm {
    /// `ActiveWorkbook`: the workbook the active sheet belongs to.
    pub(crate) fn active_workbook_ref(&self) -> ObjectRef {
        match self.active_scope() {
            WorkbookScope::This => ObjectRef::Workbook,
            WorkbookScope::Host(index) => ObjectRef::HostWorkbook(index),
        }
    }
}

impl Vm {
    /// `wb.Worksheets(x)`: the sheet `x` of that workbook. An argument
    /// already qualified by the parser (`ThisWorkbook.Worksheets(...)`)
    /// keeps its own workbook.
    pub(crate) fn workbook_sheet(
        &mut self,
        workbook: &ObjectRef,
        arg: &Expr,
    ) -> Result<ObjectRef, String> {
        if matches!(arg, Expr::WorkbookQualifiedSheet { .. }) {
            let (key, display) = self.resolve_sheet_expr(arg)?;
            self.require_sheet_exists(&display, &key)?;
            return Ok(ObjectRef::Worksheet(key));
        }
        let scope = match workbook {
            ObjectRef::HostWorkbook(index) => WorkbookScope::Host(*index),
            _ => WorkbookScope::This,
        };
        let value = self.eval_expr(arg)?;
        let (key, display) = self.resolve_sheet_in_scope(scope, value)?;
        self.require_sheet_exists(&display, &key)?;
        Ok(ObjectRef::Worksheet(key))
    }
}

impl Vm {
    /// The sheets of a workbook in tab order, as `For Each` items.
    pub(super) fn workbook_sheet_objects(
        &self,
        workbook: &ObjectRef,
    ) -> Result<Vec<CollectionValue>, String> {
        let keys = match workbook {
            ObjectRef::Workbook => &self.0.xl.sheet_order,
            ObjectRef::HostWorkbook(index) => &self.0.xl.host_workbooks[*index].sheet_keys,
            ObjectRef::Nothing => return Err(OBJECT_NOT_SET.to_string()),
            _ => return Err("For Each over .Worksheets needs a Workbook".to_string()),
        };
        Ok(keys
            .iter()
            .map(|key| CollectionValue::Object(ObjectRef::Worksheet(key.clone())))
            .collect())
    }
}

impl Vm {
    /// Adding, deleting or renaming sheets of a host workbook is not
    /// modeled; refuse it instead of changing ThisWorkbook by mistake.
    pub(crate) fn reject_host_structure_edit(&self, key: &str, what: &str) -> Result<(), String> {
        match self.host_of_key(key) {
            Some(index) => Err(format!(
                "{} in '{}' is not supported (only cell contents of other workbooks can change)",
                what, self.0.xl.host_workbooks[index].name
            )),
            None => Ok(()),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser;

    fn data_workbook() -> Vec<HostSheet> {
        let mut data = HashMap::new();
        data.insert((1, 1), Variant::Str("id".into()));
        data.insert((1, 2), Variant::Str("city".into()));
        data.insert((2, 1), Variant::Integer(1));
        data.insert((2, 2), Variant::Str("東京".into()));
        data.insert((3, 1), Variant::Integer(2));
        data.insert((3, 2), Variant::Str("大阪".into()));
        let mut other = HashMap::new();
        other.insert((1, 1), Variant::Str("other".into()));
        vec![("Data".into(), data), ("Other".into(), other)]
    }

    fn vm_with_host() -> Vm {
        let mut vm = Vm::new();
        vm.add_host_workbook("data.xlsx", data_workbook()).unwrap();
        vm
    }

    fn run(vm: &mut Vm, body: &str) -> Result<(), String> {
        let src = format!("Sub Main()\n{body}\nEnd Sub\n");
        let prog = parser::parse(&src).map_err(|e| e.to_string())?;
        vm.run_sub(&prog, "Main")
    }

    #[test]
    fn open_is_blocked_unless_the_host_provided_the_file() {
        let mut vm = Vm::new();
        let err = run(
            &mut vm,
            "    Set wb = Workbooks.Open(\"C:\\in\\data.xlsx\")",
        )
        .unwrap_err();
        assert!(err.starts_with("SECURITY:"), "{err}");
        assert_eq!(
            vm.take_runtime_failure(),
            Some(RuntimeFailureKind::SecurityBlockedExternalEffect)
        );
        let mut vm = vm_with_host();
        let err = run(&mut vm, "    Workbooks.Open \"other.xlsx\"").unwrap_err();
        assert!(err.starts_with("SECURITY:"), "{err}");
    }

    #[test]
    fn copy_between_workbooks_through_a_variable() {
        let mut vm = vm_with_host();
        run(
            &mut vm,
            "    Dim wb As Workbook\n    Set wb = Workbooks.Open(\"/in/DATA.xlsx\")\n    \
             n = wb.Worksheets(\"Data\").Cells(Rows.Count, 1).End(xlUp).Row\n    \
             wb.Worksheets(\"Data\").Range(\"A1:B\" & n).Copy ThisWorkbook.Worksheets(1).Range(\"C1\")\n    \
             ThisWorkbook.Worksheets(1).Range(\"A1\").Value = wb.Name & \"|\" & Workbooks.Count & \"|\" & wb.Worksheets.Count\n    \
             wb.Close SaveChanges:=False\n    Range(\"A2\").Value = Workbooks.Count",
        )
        .unwrap();
        assert_eq!(vm.get_cell(3, 4), Variant::Str("大阪".into()));
        assert_eq!(vm.get_cell(1, 1), Variant::Str("data.xlsx|2|2".into()));
        assert_eq!(vm.get_cell(2, 1), Variant::Integer(1));
        assert_eq!(vm.sheet_names(), vec!["sheet1".to_string()]);
    }

    #[test]
    fn open_activates_the_workbook_until_close_or_the_end_of_the_run() {
        let mut vm = vm_with_host();
        run(
            &mut vm,
            "    Workbooks.Open Filename:=\"data.xlsx\", ReadOnly:=True\n    \
             x = Range(\"B2\").Value\n    y = Worksheets(2).Range(\"A1\").Value\n    \
             z = ActiveWorkbook.Name & \"/\" & ActiveSheet.Name\n    \
             Range(\"C1\").Value = \"written\"\n    \
             s = \"\"\n    For Each ws In ActiveWorkbook.Worksheets\n        s = s & ws.Name\n    Next\n    \
             ThisWorkbook.Worksheets(1).Range(\"A1\").Value = x & y & z & s\n    \
             With ActiveWorkbook.Worksheets(\"Data\")\n        .Range(\"D1\").Value = 4\n    End With",
        )
        .unwrap();
        assert_eq!(
            vm.get_cell(1, 1),
            Variant::Str("東京otherdata.xlsx/DataDataOther".into())
        );
        // The run ends with ThisWorkbook active again.
        assert_eq!(vm.get_cell(1, 3), Variant::Empty);
        let cells = vm.host_workbook_cells("data.xlsx", "data").unwrap();
        assert_eq!(cells[&(1, 3)].value, Variant::Str("written".into()));
        assert_eq!(cells[&(1, 4)].value, Variant::Integer(4));
    }

    #[test]
    fn sheet_variables_keep_their_workbook_while_another_is_active() {
        let mut vm = vm_with_host();
        run(
            &mut vm,
            "    Set mine = ThisWorkbook.Worksheets(1)\n    Set wb = Workbooks.Open(\"data.xlsx\")\n    \
             Set theirs = wb.Worksheets(2)\n    mine.Range(\"A1\").Value = mine.Name & mine.Index & \"/\" & theirs.Name & theirs.Index\n    \
             mine.Activate\n    Range(\"A2\").Value = ActiveWorkbook.Name = wb.Name",
        )
        .unwrap();
        assert_eq!(vm.get_cell(1, 1), Variant::Str("sheet11/Other2".into()));
        assert_eq!(vm.get_cell(2, 1), Variant::Boolean(false));
    }

    #[test]
    fn workbooks_by_index_and_name_and_close() {
        let mut vm = vm_with_host();
        run(
            &mut vm,
            "    a = Workbooks(2).Name\n    b = Workbooks(\"data\").Worksheets(1).Range(\"A2\").Value\n    \
             Workbooks(\"data.xlsx\").Close\n    Range(\"A1\").Value = a & b & Workbooks.Count",
        )
        .unwrap();
        assert_eq!(vm.get_cell(1, 1), Variant::Str("data.xlsx11".into()));
        let err = run(
            &mut vm,
            "    x = Workbooks(\"data.xlsx\").Worksheets(1).Range(\"A1\").Value",
        )
        .unwrap_err();
        assert!(err.contains("not found"), "{err}");
    }

    #[test]
    fn saving_and_structure_edits_are_refused() {
        for (body, expected) in [
            (
                "    Set wb = Workbooks.Open(\"data.xlsx\")\n    wb.Save",
                "SECURITY:",
            ),
            (
                "    Set wb = Workbooks.Open(\"data.xlsx\")\n    wb.Close SaveChanges:=True",
                "SECURITY:",
            ),
            ("    ThisWorkbook.Close", "SECURITY:"),
            (
                "    Workbooks.Open \"data.xlsx\"\n    Worksheets.Add",
                "not supported",
            ),
            (
                "    Set wb = Workbooks.Open(\"data.xlsx\")\n    wb.Worksheets(2).Delete",
                "not supported",
            ),
            (
                "    Set wb = Workbooks.Open(\"data.xlsx\")\n    wb.Worksheets(1).Name = \"X\"",
                "not supported",
            ),
        ] {
            let mut vm = vm_with_host();
            let err = run(&mut vm, body).unwrap_err();
            assert!(err.contains(expected), "{body}: {err}");
        }
    }

    #[test]
    fn host_workbook_names_must_be_unique_and_valid() {
        let mut vm = vm_with_host();
        assert!(vm.add_host_workbook("DATA.XLSX", data_workbook()).is_err());
        assert!(vm.add_host_workbook("a]b.xlsx", data_workbook()).is_err());
        assert!(vm.add_host_workbook("empty.xlsx", Vec::new()).is_err());
        assert_eq!(vm.host_workbook_names(), vec!["data.xlsx".to_string()]);
    }
}
