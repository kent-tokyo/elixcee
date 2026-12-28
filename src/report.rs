//! `elixcee report`: whether a workbook can be run without Excel, and why
//! not. A static reading of the file; no macro is run, so a `ready` verdict
//! means nothing was found, not that the results are proven to match.

use crate::diagnostics::json_string;
use crate::formula::{self, FormulaExpr};
use crate::{check, parser, reader, vm::Vm};
use std::collections::{BTreeMap, BTreeSet, HashSet};

/// How much work a finding means, worst last.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Level {
    /// Worth a look; nothing has to change.
    Review,
    /// Something in the workbook has to change, or be supplied by the host.
    Change,
    /// elixcee cannot do this.
    Blocker,
}

impl Level {
    fn as_str(self) -> &'static str {
        match self {
            Level::Review => "review",
            Level::Change => "change",
            Level::Blocker => "blocker",
        }
    }
}

#[derive(Debug, Clone)]
pub struct Item {
    pub level: Level,
    pub code: &'static str,
    pub message: String,
    /// Where it was found: `Module1:12`, part names, or function names.
    pub at: Vec<String>,
}

#[derive(Debug, Clone)]
pub struct Report {
    pub sheets: usize,
    pub formulas: usize,
    pub modules: usize,
    pub code_lines: usize,
    pub procedures: usize,
    /// Worst first.
    pub items: Vec<Item>,
}

impl Report {
    /// `blocked`, `needs_changes`, `review` or `ready`.
    pub fn verdict(&self) -> &'static str {
        match self.items.iter().map(|item| item.level).max() {
            Some(Level::Blocker) => "blocked",
            Some(Level::Change) => "needs_changes",
            Some(Level::Review) => "review",
            None => "ready",
        }
    }

    pub fn to_json(&self) -> String {
        let items: Vec<String> = self
            .items
            .iter()
            .map(|item| {
                let at: Vec<String> = item.at.iter().map(|a| json_string(a)).collect();
                format!(
                    "{{\"level\":\"{}\",\"code\":\"{}\",\"message\":{},\"at\":[{}]}}",
                    item.level.as_str(),
                    item.code,
                    json_string(&item.message),
                    at.join(",")
                )
            })
            .collect();
        format!(
            "{{\"schema_version\":1,\"verdict\":\"{}\",\"sheets\":{},\"formulas\":{},\
             \"modules\":{},\"code_lines\":{},\"procedures\":{},\"items\":[{}]}}",
            self.verdict(),
            self.sheets,
            self.formulas,
            self.modules,
            self.code_lines,
            self.procedures,
            items.join(",")
        )
    }

    pub fn to_plain_text(&self) -> String {
        let mut out = format!(
            "verdict: {}\nsheets: {}, formulas: {}, VBA modules: {}, lines: {}, procedures: {}\n",
            self.verdict(),
            self.sheets,
            self.formulas,
            self.modules,
            self.code_lines,
            self.procedures
        );
        for item in &self.items {
            out.push_str(&format!(
                "\n[{}] {}: {}\n",
                item.level.as_str(),
                item.code,
                item.message
            ));
            let shown = item.at.len().min(10);
            if shown > 0 {
                out.push_str(&format!("  {}", item.at[..shown].join(", ")));
                if item.at.len() > shown {
                    out.push_str(&format!(" (+{} more)", item.at.len() - shown));
                }
                out.push('\n');
            }
        }
        out
    }
}

/// Findings gathered by code, so that one cause is one entry.
#[derive(Default)]
struct Items(BTreeMap<&'static str, (Level, &'static str, BTreeSet<String>)>);

impl Items {
    fn add(&mut self, level: Level, code: &'static str, message: &'static str, at: String) {
        let entry = self
            .0
            .entry(code)
            .or_insert_with(|| (level, message, BTreeSet::new()));
        if !at.is_empty() {
            entry.2.insert(at);
        }
    }

    fn finish(self) -> Vec<Item> {
        let mut items: Vec<Item> = self
            .0
            .into_iter()
            .map(|(code, (level, message, at))| Item {
                level,
                code,
                message: message.to_string(),
                at: at.into_iter().collect(),
            })
            .collect();
        items.sort_by(|a, b| b.level.cmp(&a.level).then(a.code.cmp(b.code)));
        items
    }
}

/// Read the workbook at `path` and report what running it without Excel would
/// take. An `Err` means the file could not be read at all.
pub fn migration_report(path: &str) -> Result<Report, String> {
    let sheets = reader::read_workbook(path)?;
    let mut items = Items::default();
    let mut report = Report {
        sheets: sheets.len(),
        formulas: 0,
        modules: 0,
        code_lines: 0,
        procedures: 0,
        items: Vec::new(),
    };

    let modules = match reader::read_vba_modules(path) {
        Ok(modules) => modules,
        Err(error) => {
            items.add(
                Level::Blocker,
                "vba_unreadable",
                "the VBA project could not be read",
                error,
            );
            Vec::new()
        }
    };
    let udfs = check_modules(&modules, &mut report, &mut items);

    let mut functions: BTreeMap<String, BTreeSet<String>> = BTreeMap::new();
    for sheet in &sheets {
        report.formulas += sheet.formulas.len();
        for (&(row, col), text) in &sheet.formulas {
            let Ok(expr) = formula::parse(text) else {
                // Table references are rewritten before evaluation.
                if !text.contains('[') {
                    items.add(
                        Level::Change,
                        "formula_not_parsed",
                        "formulas elixcee cannot parse; their saved values are kept",
                        cell_name(&sheet.name, row, col),
                    );
                }
                continue;
            };
            let mut names = Vec::new();
            function_names(&expr, &mut names);
            for name in names {
                functions
                    .entry(name)
                    .or_default()
                    .insert(cell_name(&sheet.name, row, col));
            }
        }
    }
    let mut probe = Vm::new();
    for (name, cells) in functions {
        if is_known_function(&mut probe, &name) {
            continue;
        }
        let at = format!("{name} ({})", cells.first().map_or("", String::as_str));
        if udfs.contains(&name.to_ascii_lowercase()) {
            items.add(
                Level::Change,
                "vba_function_in_formula",
                "formulas that call a VBA function are not recalculated",
                at,
            );
        } else {
            items.add(
                Level::Change,
                "unsupported_function",
                "worksheet functions elixcee does not calculate",
                at,
            );
        }
    }

    check_parts(path, &mut items)?;
    report.items = items.finish();
    Ok(report)
}

fn cell_name(sheet: &str, row: u32, col: u32) -> String {
    let mut letters = Vec::new();
    let mut col = col;
    while col > 0 {
        col -= 1;
        letters.push(b'A' + (col % 26) as u8);
        col /= 26;
    }
    letters.reverse();
    format!("{sheet}!{}{row}", String::from_utf8_lossy(&letters))
}

fn function_names(expr: &FormulaExpr, out: &mut Vec<String>) {
    match expr {
        FormulaExpr::FuncCall { name, args } => {
            out.push(name.clone());
            // LET and LAMBDA introduce names that are called like functions.
            if name != "LET" && name != "LAMBDA" {
                for arg in args {
                    function_names(arg, out);
                }
            }
        }
        FormulaExpr::Call { callee, args } => {
            function_names(callee, out);
            for arg in args {
                function_names(arg, out);
            }
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            function_names(lhs, out);
            function_names(rhs, out);
        }
        FormulaExpr::UnaryMinus(inner) => function_names(inner, out),
        _ => {}
    }
}

/// A name the evaluator does not know gives `#NAME?`; a known one called
/// with no arguments gives a value or a different error.
fn is_known_function(vm: &mut Vm, name: &str) -> bool {
    if vm.set_cell_formula(1, 1, &format!("={name}()")).is_err() {
        return true;
    }
    let _ = vm.recalculate_all();
    !matches!(
        vm.get_cell(1, 1),
        crate::vm::Variant::Error(crate::vm::ExcelError::Name)
    )
}

/// Check the VBA source, returning the lowercase names of its functions.
fn check_modules(
    modules: &[reader::VbaModule],
    report: &mut Report,
    items: &mut Items,
) -> HashSet<String> {
    let mut parsed = Vec::new();
    let mut udfs = HashSet::new();
    for module in modules {
        let lines = module
            .source
            .lines()
            .map(str::trim)
            .filter(|l| !l.is_empty() && !l.starts_with('\'') && !l.starts_with("Attribute "))
            .count();
        // Every sheet has a module; only those with code count.
        if lines == 0 && module.kind != reader::VbaModuleKind::Form {
            continue;
        }
        report.modules += 1;
        report.code_lines += lines;
        if module.lossy {
            items.add(
                Level::Change,
                "text_not_decoded",
                "non-ASCII text in the macros could not be decoded",
                module.name.clone(),
            );
        }
        if module.kind == reader::VbaModuleKind::Form {
            items.add(
                Level::Blocker,
                "userform",
                "UserForms cannot be shown",
                module.name.clone(),
            );
        }
        scan_source(module, items);
        match parser::parse_with_span(&module.source) {
            Ok(mut program) => {
                if module.kind == reader::VbaModuleKind::Class {
                    program.is_class_module = true;
                    program.class_fields.append(&mut program.module_variables);
                }
                report.procedures += program.subs.len() + program.funcs.len();
                udfs.extend(program.funcs.iter().map(|f| f.name.to_ascii_lowercase()));
                parsed.push((module, program));
            }
            Err(error) => {
                let at = crate::diagnostics::locate(&module.source, &module.name, error.span);
                items.add(
                    Level::Blocker,
                    "vba_parse_error",
                    "VBA that elixcee cannot parse",
                    format!("{}:{} {}", module.name, at.line, error.message),
                );
            }
        }
    }
    for (module, _) in &parsed {
        let others: HashSet<String> = parsed
            .iter()
            .filter(|(other, program)| other.name != module.name && !program.is_class_module)
            .flat_map(|(_, program)| {
                let subs = program.subs.iter().map(|s| s.name.clone());
                subs.chain(program.funcs.iter().map(|f| f.name.clone()))
            })
            .collect();
        for diag in check::run_check_in_project(&module.source, &module.name, None, &others) {
            let line = diag.location.as_ref().map_or(0, |l| l.line);
            let at = format!("{}:{line} {}", module.name, diag.message);
            let (level, code, message) = match diag.kind {
                "interactive_call" => (
                    Level::Change,
                    "interactive_call",
                    "dialogs need an answer from the host",
                ),
                "undefined_sub_or_function" => {
                    (Level::Change, "unknown_call", "calls elixcee does not know")
                }
                "scheduled_call" => (
                    Level::Change,
                    "scheduled_call",
                    "Application.OnTime does not schedule anything",
                ),
                "file_system_access" => (
                    Level::Review,
                    "file_access",
                    "the macros read or write files",
                ),
                _ if diag.severity == "error" => (
                    Level::Change,
                    "vba_error",
                    "problems found by `elixcee check`",
                ),
                _ => continue,
            };
            items.add(level, code, message, at);
        }
    }
    udfs
}

/// Constructs that are easier to see in the text than in the syntax tree.
fn scan_source(module: &reader::VbaModule, items: &mut Items) {
    const EVENTS: [&str; 6] = [
        "workbook_open",
        "workbook_beforeclose",
        "workbook_beforesave",
        "worksheet_change",
        "worksheet_selectionchange",
        "auto_open",
    ];
    for (index, line) in module.source.lines().enumerate() {
        let lower = line.trim().to_ascii_lowercase();
        if lower.starts_with('\'') {
            continue;
        }
        let at = || format!("{}:{}", module.name, index + 1);
        let words: Vec<&str> = lower
            .split(|c: char| !c.is_ascii_alphanumeric() && c != '_')
            .filter(|w| !w.is_empty())
            .collect();
        if words.iter().take(3).any(|w| *w == "declare") {
            items.add(
                Level::Blocker,
                "native_api",
                "Declare statements call native libraries",
                at(),
            );
        }
        if words.first().is_some_and(|w| *w != "end")
            && let Some(i) = words.iter().position(|w| *w == "sub")
            && let Some(name) = words.get(i + 1)
            && EVENTS.contains(name)
        {
            items.add(
                Level::Review,
                "event_handler",
                "event handlers run only when the host calls them",
                format!("{}.{name}", module.name),
            );
        }
        for call in ["createobject(", "getobject("] {
            for (at_byte, _) in lower.match_indices(call) {
                let argument = lower[at_byte + call.len()..]
                    .split(')')
                    .next()
                    .unwrap_or("")
                    .trim();
                if argument != "\"scripting.dictionary\"" {
                    items.add(
                        Level::Blocker,
                        "external_object",
                        "objects from other applications are not available",
                        format!("{} {argument}", at()),
                    );
                }
            }
        }
        if words.contains(&"sendkeys") {
            items.add(Level::Blocker, "send_keys", "SendKeys has no target", at());
        }
    }
}

/// Workbook parts that only Excel can act on.
fn check_parts(path: &str, items: &mut Items) -> Result<(), String> {
    let file = std::fs::File::open(path).map_err(|e| format!("cannot read '{path}': {e}"))?;
    // `.xls` and text formats have no parts to list.
    let Ok(zip) = zip::ZipArchive::new(file) else {
        return Ok(());
    };
    const PARTS: [(&str, Level, &str, &str); 8] = [
        (
            "xl/activex/",
            Level::Blocker,
            "activex",
            "ActiveX controls do not run",
        ),
        (
            "xl/macrosheets/",
            Level::Blocker,
            "excel4_macros",
            "Excel 4.0 macro sheets do not run",
        ),
        (
            "xl/ctrlprops/",
            Level::Review,
            "form_controls",
            "buttons and other controls are kept but cannot be clicked",
        ),
        (
            "xl/pivottables/",
            Level::Review,
            "pivot_tables",
            "pivot tables are not refreshed",
        ),
        (
            "xl/externallinks/",
            Level::Review,
            "external_links",
            "links to other workbooks are not followed",
        ),
        (
            "xl/connections.xml",
            Level::Review,
            "data_connections",
            "data connections and queries are not refreshed",
        ),
        (
            "xl/model/",
            Level::Review,
            "data_model",
            "the data model is not calculated",
        ),
        (
            "customui/",
            Level::Review,
            "custom_ribbon",
            "custom ribbon buttons are not available",
        ),
    ];
    for name in zip.file_names().filter_map(Result::ok) {
        let lower = name.to_ascii_lowercase();
        if lower.ends_with(".rels") || lower.ends_with('/') {
            continue;
        }
        for (prefix, level, code, message) in PARTS {
            if lower.starts_with(prefix) {
                items.add(level, code, message, name.to_string());
            }
        }
    }
    Ok(())
}
