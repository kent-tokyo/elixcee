//! `elixcee report`: whether a workbook can be run without Excel, and why
//! not. A static reading of the file; no macro is run, so a `ready` verdict
//! means nothing was found, not that the results are proven to match.

mod assess;
pub use assess::{
    Assessment, Entry, MacroRun, Mismatch, OutputComparison, Verification, VerifyOptions, assess,
    assess_directory, directory_json, directory_text, to_html,
};

use crate::diagnostics::json_string;
use crate::formula::{self, FormulaExpr};
use crate::{check, parser, reader, vm::Vm};
use std::collections::{BTreeMap, BTreeSet, HashSet};

/// What to do about a finding, by its `code`.
pub fn fix_hint(code: &str) -> &'static str {
    match code {
        "vba_unreadable" => "Open the workbook in Excel, save the VBA project again and retry.",
        "vba_parse_error" => {
            "Rewrite the reported line, or report the syntax to the elixcee project."
        }
        "userform" => {
            "Replace the form with inputs from the host (cells, --input, or your own UI)."
        }
        "native_api" => "Replace the Declare call with VBA code or a function of the host.",
        "external_object" => {
            "Move the work on the other application into the host program; only Scripting.Dictionary is built in."
        }
        "send_keys" => "Replace the keystrokes with direct object model calls.",
        "activex" => "Replace the control with a macro the host calls directly.",
        "excel4_macros" => "Rewrite the macro sheet as VBA procedures.",
        "formula_not_parsed" => "Rewrite the formula, or keep relying on the value Excel saved.",
        "external_reference" => "Copy the linked values into this workbook.",
        "unsupported_function" => "Compute the value with supported functions or in the host.",
        "external_service_function" => "Fetch the data in the host and write it into cells.",
        "vba_function_in_formula" => {
            "Call the function from a macro and write its result into the cell."
        }
        "text_not_decoded" => {
            "Use a build with the legacy-formats feature, or keep non-ASCII text in cells."
        }
        "interactive_call" => "Pass the answers with --input or InputBox responses from the host.",
        "unknown_call" => "Define the procedure in the project or replace the call.",
        "scheduled_call" => "Schedule the macro from the host.",
        "file_access" => "Check the paths; the host must allow them.",
        "vba_error" => "Fix the problem that `elixcee check` reports.",
        "event_handler" => "Call the event from the host where the workbook relies on it.",
        "form_controls" => "Run the control's macro from the host.",
        "pivot_tables" => "Refresh the pivot table in Excel, or compute the summary in a macro.",
        "external_links" => "Copy the linked values into this workbook.",
        "data_connections" => "Load the data in the host and write it into cells.",
        "data_model" => "Move the measures into worksheet formulas or the host.",
        "custom_ribbon" => "Call the ribbon's macros from the host.",
        "result_mismatch" => {
            "Compare the cells with Excel and report the difference if Excel is right."
        }
        "output_mismatch" => {
            "Compare the cells with Excel's copy and fix or report the macro that differs."
        }
        "output_layout" => "Compare the formatting with Excel's copy before relying on it.",
        "recalc_failed" => "Fix the formula named in the error.",
        "macro_failed" => "Fix the reported error before moving this macro.",
        "macro_skipped" => "Check that the skipped statements do not change results.",
        _ => "",
    }
}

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
                    "{{\"level\":\"{}\",\"code\":\"{}\",\"message\":{},\"fix\":{},\"at\":[{}]}}",
                    item.level.as_str(),
                    item.code,
                    json_string(&item.message),
                    json_string(fix_hint(item.code)),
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
            let fix = fix_hint(item.code);
            if !fix.is_empty() {
                out.push_str(&format!("  fix: {fix}\n"));
            }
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
    // Loaded only if a formula needs the workbook's tables to be read.
    let mut tables: Option<Option<Vm>> = None;
    for sheet in &sheets {
        report.formulas += sheet.formulas.len();
        for (&(row, col), text) in &sheet.formulas {
            let Ok(expr) = formula::parse(text) else {
                if refers_to_another_workbook(text) {
                    items.add(
                        Level::Review,
                        "external_reference",
                        "formulas that read other workbooks keep their saved values",
                        cell_name(&sheet.name, row, col),
                    );
                    continue;
                }
                // Table references are rewritten before evaluation.
                let vm = tables.get_or_insert_with(|| {
                    let mut vm = Vm::new();
                    vm.load_workbook_file(path).ok().map(|_| vm)
                });
                let resolved = text.contains('[')
                    && vm
                        .as_ref()
                        .is_some_and(|vm| vm.parses_with_tables(&sheet.name, row, text));
                if !resolved {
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
        let at = format!("{name} ({})", cells.first().map_or("", String::as_str));
        if EXTERNAL_SERVICE_FUNCTIONS.contains(&name.as_str()) {
            items.add(
                Level::Change,
                "external_service_function",
                "worksheet functions that need an outside service are not calculated",
                at,
            );
            continue;
        }
        if is_known_function(&mut probe, &name) {
            continue;
        }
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

/// Dispatched by the evaluator, but only to say that it cannot answer.
const EXTERNAL_SERVICE_FUNCTIONS: [&str; 13] = [
    "CALL",
    "CUBEKPIMEMBER",
    "CUBEMEMBER",
    "CUBEMEMBERPROPERTY",
    "CUBERANKEDMEMBER",
    "CUBESET",
    "CUBESETCOUNT",
    "CUBEVALUE",
    "IMAGE",
    "REGISTER.ID",
    "RTD",
    "STOCKHISTORY",
    "WEBSERVICE",
];

/// `[1]Sheet1!A1` or `'C:\[Book.xlsx]Sheet1'!A1`: a bracket that names a
/// file, as opposed to a table column.
fn refers_to_another_workbook(formula: &str) -> bool {
    let mut in_string = false;
    let chars: Vec<char> = formula.chars().collect();
    for (i, &c) in chars.iter().enumerate() {
        if c == '"' {
            in_string = !in_string;
        }
        if in_string || c != '[' {
            continue;
        }
        let Some(end) = chars[i + 1..].iter().position(|&c| c == ']') else {
            continue;
        };
        let inside: String = chars[i + 1..i + 1 + end].iter().collect();
        let numbered = !inside.is_empty() && inside.chars().all(|c| c.is_ascii_digit());
        let file = inside.to_ascii_lowercase().contains(".xls");
        // A table column is followed by `]`, `,` or an operator, not by a
        // sheet name and `!`.
        let then_sheet = chars[i + end + 2..]
            .iter()
            .find(|c| !(c.is_alphanumeric() || **c == '_' || **c == ' ' || **c == '\''))
            == Some(&'!');
        if file || (numbered && then_sheet) {
            return true;
        }
    }
    false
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
                for sub in &program.subs {
                    if is_event(module.kind, &sub.name) {
                        items.add(
                            Level::Review,
                            "event_handler",
                            "event handlers run only when the host calls them",
                            format!("{}.{}", module.name, sub.name.to_ascii_lowercase()),
                        );
                    }
                }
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

/// Procedures Excel calls by itself. In the code behind a workbook or sheet
/// that is every `Object_Event` name; `Auto_Open` and the like also count in
/// a standard module.
fn is_event(kind: reader::VbaModuleKind, name: &str) -> bool {
    let name = name.to_ascii_lowercase();
    if matches!(
        name.as_str(),
        "auto_open" | "auto_close" | "auto_activate" | "auto_deactivate"
    ) {
        return true;
    }
    match kind {
        reader::VbaModuleKind::Document => name.split_once('_').is_some(),
        reader::VbaModuleKind::Standard => {
            name.starts_with("workbook_") || name.starts_with("worksheet_")
        }
        _ => false,
    }
}

/// `line` with string contents and any comment replaced by spaces, so that
/// words in them are not taken for code. Byte offsets are kept.
fn code_only(line: &str) -> String {
    let mut out = String::with_capacity(line.len());
    let mut in_string = false;
    let mut comment = false;
    for c in line.chars() {
        if !in_string && c == '\'' {
            comment = true;
        }
        if c == '"' && !comment {
            in_string = !in_string;
            out.push(c);
        } else if comment || in_string {
            (0..c.len_utf8()).for_each(|_| out.push(' '));
        } else {
            out.push(c);
        }
    }
    let rem = out.trim_start();
    if rem == "rem" || rem.starts_with("rem ") {
        return String::new();
    }
    out
}

/// Constructs that are easier to see in the text than in the syntax tree.
fn scan_source(module: &reader::VbaModule, items: &mut Items) {
    for (index, line) in module.source.lines().enumerate() {
        let lower = line.trim().to_ascii_lowercase();
        let code = code_only(&lower);
        let at = || format!("{}:{}", module.name, index + 1);
        let words: Vec<&str> = code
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
        for call in ["createobject(", "getobject("] {
            for (at_byte, _) in code.match_indices(call) {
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
        for pair in words.windows(2) {
            if pair[0] == "new"
                && matches!(
                    pair[1],
                    "outlook" | "word" | "powerpoint" | "access" | "adodb" | "msxml2" | "wscript"
                )
            {
                items.add(
                    Level::Blocker,
                    "external_object",
                    "objects from other applications are not available",
                    format!("{} {}", at(), pair[1]),
                );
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
