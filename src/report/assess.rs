//! `report --verify`, `--directory` and `--html`: what a static reading
//! cannot say. Formulas are recalculated and compared with the values Excel
//! saved, and macros named by the caller are run in memory. Nothing is
//! written back to the workbook, and macros get no file system access.

use super::{Item, Level, Report, cell_name, fix_hint, migration_report};
use crate::diagnostics::json_string;
use crate::formula::{self, FormulaExpr, FormulaLocale};
use crate::vm::{Variant, Vm};
use crate::{parser, reader};
use std::collections::{BTreeMap, BTreeSet};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc;
use std::time::Duration;

/// How many differing cells are kept; all of them are counted.
const KEPT_MISMATCHES: usize = 100;

#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct VerifyOptions {
    /// Macros to run, each on its own copy of the workbook.
    pub macros: Vec<String>,
    pub formula_locale: FormulaLocale,
    /// Limit for the recalculation and for each macro.
    pub timeout: Duration,
    /// Behave like Excel where VBA defaults differ ([`Vm::set_excel_compat`]).
    pub excel_compat: bool,
    /// A copy of the workbook saved by Excel after it ran the same macros.
    /// The cells elixcee ends with are compared with the ones in it.
    pub expected: Option<String>,
    /// Run `macros` one after another on one copy of the workbook.
    pub sequence: bool,
}

impl Default for VerifyOptions {
    fn default() -> Self {
        Self {
            macros: Vec::new(),
            formula_locale: FormulaLocale::default(),
            timeout: Duration::from_secs(60),
            excel_compat: false,
            expected: None,
            sequence: false,
        }
    }
}

/// A cell whose recalculated value is not the one Excel saved.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct Mismatch {
    /// `propagated`, `external`, `unsupported`, `rounding`, `stale` or `unexplained`;
    /// `output` for a cell that differs after the macros.
    pub cause: &'static str,
    pub cell: String,
    pub formula: String,
    pub saved: String,
    pub calculated: String,
}

#[derive(Debug, Clone)]
pub struct MacroRun {
    pub name: String,
    /// `None` if it finished.
    pub error: Option<String>,
    /// Reasons of the statements elixcee did not carry out.
    pub skipped: Vec<String>,
}

/// The cells after the macros against the ones Excel saved.
#[derive(Debug, Clone, Default)]
#[non_exhaustive]
pub struct OutputComparison {
    pub compared: usize,
    pub differ: usize,
    pub mismatches: Vec<Mismatch>,
}

#[derive(Debug, Clone, Default)]
#[non_exhaustive]
pub struct Verification {
    pub compared: usize,
    pub mismatched: usize,
    /// Formula cells with no saved value, that follow a volatile function, or
    /// a formula elixcee does not read.
    pub not_checked: usize,
    pub mismatches: Vec<Mismatch>,
    pub macros: Vec<MacroRun>,
    /// How many of all the differing cells have each [`Mismatch::cause`].
    pub causes: BTreeMap<&'static str, usize>,
    /// Set when [`VerifyOptions::expected`] was given.
    pub output: Option<OutputComparison>,
}

impl Verification {
    /// The share of compared formulas that match, and of all formulas that
    /// were compared, in percent. `None` if nothing was compared.
    pub fn rates(&self) -> Option<(f64, f64)> {
        if self.compared == 0 {
            return None;
        }
        let percent = |n: usize, of: usize| n as f64 * 100.0 / of as f64;
        Some((
            percent(self.compared - self.mismatched, self.compared),
            percent(self.compared, self.compared + self.not_checked),
        ))
    }
}

/// A [`Report`] and, if it was asked for, what running the workbook showed.
#[derive(Debug, Clone)]
pub struct Assessment {
    pub report: Report,
    pub verification: Option<Verification>,
}

impl Assessment {
    /// [`Report::verdict`], or `verified`: nothing was found and every
    /// formula matched Excel's saved value. A workbook with macros also has
    /// to end with the cells Excel saved after running them
    /// ([`VerifyOptions::expected`]); that they ran is not enough.
    pub fn verdict(&self) -> &'static str {
        let verdict = self.report.verdict();
        let Some(v) = &self.verification else {
            return verdict;
        };
        let checked = if self.report.procedures == 0 && v.macros.is_empty() {
            v.compared > 0
        } else {
            v.output
                .as_ref()
                .is_some_and(|o| o.compared > 0 && o.differ == 0)
        };
        if verdict == "ready" && checked && v.not_checked == 0 {
            "verified"
        } else {
            verdict
        }
    }

    /// What was not looked at, one line each.
    pub fn unchecked(&self) -> Vec<String> {
        let Some(v) = &self.verification else {
            return vec!["formulas and macros were not run".to_string()];
        };
        let mut out = Vec::new();
        if v.not_checked > 0 {
            out.push(format!("{} formulas were not compared", v.not_checked));
        }
        if v.macros.is_empty() {
            if self.report.procedures > 0 {
                out.push("no macro was run".to_string());
            }
        } else if v.output.is_none() {
            out.push("macro output was not compared with Excel's".to_string());
        }
        out
    }

    pub fn to_json(&self) -> String {
        let mut json = self.report.to_json();
        let Some(v) = &self.verification else {
            return json;
        };
        json = json.replacen(
            &format!("\"verdict\":\"{}\"", self.report.verdict()),
            &format!("\"verdict\":\"{}\"", self.verdict()),
            1,
        );
        let mismatches: Vec<String> = v.mismatches.iter().map(mismatch_json).collect();
        let macros: Vec<String> = v
            .macros
            .iter()
            .map(|run| {
                let error = run
                    .error
                    .as_deref()
                    .map_or_else(|| "null".to_string(), json_string);
                let skipped: Vec<String> = run.skipped.iter().map(|s| json_string(s)).collect();
                format!(
                    "{{\"name\":{},\"error\":{error},\"skipped\":[{}]}}",
                    json_string(&run.name),
                    skipped.join(",")
                )
            })
            .collect();
        let causes: Vec<String> = v
            .causes
            .iter()
            .map(|(cause, n)| format!("\"{cause}\":{n}"))
            .collect();
        let output = v.output.as_ref().map_or_else(
            || "null".to_string(),
            |o| {
                let rows: Vec<String> = o.mismatches.iter().map(mismatch_json).collect();
                format!(
                    "{{\"compared\":{},\"differ\":{},\"mismatches\":[{}]}}",
                    o.compared,
                    o.differ,
                    rows.join(",")
                )
            },
        );
        let unchecked: Vec<String> = self.unchecked().iter().map(|s| json_string(s)).collect();
        json.pop();
        json.push_str(&format!(
            ",\"verification\":{{\"compared\":{},\"mismatched\":{},\"not_checked\":{},\
             \"mismatches\":[{}],\"macros\":[{}],\"causes\":{{{}}},\"output\":{output},\
             \"unchecked\":[{}]}}}}",
            v.compared,
            v.mismatched,
            v.not_checked,
            mismatches.join(","),
            macros.join(","),
            causes.join(","),
            unchecked.join(",")
        ));
        json
    }

    pub fn to_plain_text(&self) -> String {
        let mut out = self.report.to_plain_text();
        let Some(v) = &self.verification else {
            return out;
        };
        out = out.replacen(self.report.verdict(), self.verdict(), 1);
        out.push_str(&format!(
            "\nverification: {} formulas compared, {} differ, {} not checked\n",
            v.compared, v.mismatched, v.not_checked
        ));
        if let Some((matched, covered)) = v.rates() {
            out.push_str(&format!(
                "  {matched:.2}% of compared formulas match, {covered:.2}% of formulas compared\n"
            ));
        }
        for (cause, n) in &v.causes {
            out.push_str(&format!("  {n} {cause}\n"));
        }
        for m in v.mismatches.iter().take(10) {
            out.push_str(&format!(
                "  {} {}: Excel {}, elixcee {} ({})\n",
                m.cell, m.formula, m.saved, m.calculated, m.cause
            ));
        }
        for run in &v.macros {
            match &run.error {
                Some(error) => out.push_str(&format!("  macro {}: {error}\n", run.name)),
                None => out.push_str(&format!(
                    "  macro {}: ran, {} skipped statements\n",
                    run.name,
                    run.skipped.len()
                )),
            }
        }
        if let Some(o) = &v.output {
            out.push_str(&format!(
                "  output: {} cells compared, {} differ\n",
                o.compared, o.differ
            ));
            for m in o.mismatches.iter().take(10) {
                out.push_str(&format!(
                    "  {}: Excel {}, elixcee {}\n",
                    m.cell, m.saved, m.calculated
                ));
            }
        }
        for line in self.unchecked() {
            out.push_str(&format!("  not checked: {line}\n"));
        }
        out
    }
}

fn mismatch_json(m: &Mismatch) -> String {
    format!(
        "{{\"cell\":{},\"formula\":{},\"saved\":{},\"calculated\":{},\"cause\":\"{}\"}}",
        json_string(&m.cell),
        json_string(&m.formula),
        json_string(&m.saved),
        json_string(&m.calculated),
        m.cause
    )
}

/// Report on one workbook, verifying it if `verify` is given.
pub fn assess(path: &str, verify: Option<&VerifyOptions>) -> Result<Assessment, String> {
    let mut report = migration_report(path)?;
    let verification = match verify {
        Some(options) => Some(run_verification(path, options, &mut report)?),
        None => None,
    };
    Ok(Assessment {
        report,
        verification,
    })
}

/// Runs `body` with a flag that turns true after `limit`.
fn with_time_limit<T>(limit: Duration, body: impl FnOnce(Arc<AtomicBool>) -> T) -> T {
    let flag = Arc::new(AtomicBool::new(false));
    // No threads there, so no limit.
    if cfg!(target_arch = "wasm32") {
        return body(flag);
    }
    let (done, wait) = mpsc::channel::<()>();
    let timer = {
        let flag = Arc::clone(&flag);
        std::thread::spawn(move || {
            if wait.recv_timeout(limit) == Err(mpsc::RecvTimeoutError::Timeout) {
                flag.store(true, Ordering::Relaxed);
            }
        })
    };
    let result = body(flag);
    drop(done);
    let _ = timer.join();
    result
}

fn load(path: &str, options: &VerifyOptions) -> Result<Vm, String> {
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.set_formula_locale(options.formula_locale);
    vm.set_excel_compat(options.excel_compat);
    vm.load_workbook_file(path)?;
    Ok(vm)
}

/// Functions whose saved value cannot be expected again.
const VOLATILE: [&str; 5] = ["TODAY(", "NOW(", "RAND(", "RANDBETWEEN(", "RANDARRAY("];

fn run_verification(
    path: &str,
    options: &VerifyOptions,
    report: &mut Report,
) -> Result<Verification, String> {
    let sheets = reader::read_workbook(path)?;
    let mut v = Verification::default();
    let mut found = Vec::new();
    if report.formulas > 0 {
        let mut vm = load(path, options)?;
        let recalculated = with_time_limit(options.timeout, |flag| {
            vm.set_cancellation(Some(flag));
            vm.recalculate_all_with_spills()
        });
        if let Err(error) = recalculated {
            found.push(item(
                Level::Change,
                "recalc_failed",
                "the workbook could not be recalculated",
                vec![error],
            ));
            v.not_checked = report.formulas;
        } else {
            vm.set_cancellation(None);
            compare_formulas(&mut vm, &sheets, &mut v)?;
            if v.mismatched > 0 {
                found.push(item(
                    Level::Change,
                    "result_mismatch",
                    "recalculated values differ from the saved ones",
                    v.mismatches.iter().map(|m| m.cell.clone()).collect(),
                ));
            }
        }
    }
    if !options.macros.is_empty() {
        let project = vba_project(path)?;
        if options.expected.is_some() && options.macros.len() > 1 && !options.sequence {
            return Err("comparing the output of several macros needs a sequence".to_string());
        }
        let mut after = None;
        if options.sequence {
            let mut vm = load(path, options)?;
            for name in &options.macros {
                let run = run_macro(&mut vm, options, &project, name);
                let failed = run.error.is_some();
                v.macros.push(run);
                // Later macros would start from a state Excel never had.
                if failed {
                    break;
                }
            }
            after = Some(vm);
        } else {
            for name in &options.macros {
                let mut vm = load(path, options)?;
                v.macros.push(run_macro(&mut vm, options, &project, name));
                after = Some(vm);
            }
        }
        if let (Some(expected), Some(mut vm)) = (&options.expected, after) {
            let output = compare_output(&mut vm, expected)?;
            let layout = compare_layout(&mut vm, &mut load(expected, options)?);
            if !layout.is_empty() {
                found.push(item(
                    Level::Review,
                    "output_layout",
                    "formats, merges or hidden rows and columns differ from Excel's copy",
                    layout,
                ));
            }
            if output.differ > 0 {
                found.push(item(
                    Level::Change,
                    "output_mismatch",
                    "cells differ from the ones Excel saved after the macros",
                    output.mismatches.iter().map(|m| m.cell.clone()).collect(),
                ));
            }
            v.output = Some(output);
        }
        let failed: Vec<String> = v
            .macros
            .iter()
            .filter_map(|r| r.error.as_ref().map(|e| format!("{}: {e}", r.name)))
            .collect();
        if !failed.is_empty() {
            found.push(item(
                Level::Change,
                "macro_failed",
                "macros that did not run to the end",
                failed,
            ));
        }
        let skipped: Vec<String> = v
            .macros
            .iter()
            .flat_map(|r| r.skipped.iter().map(|s| format!("{}: {s}", r.name)))
            .collect();
        if !skipped.is_empty() {
            found.push(item(
                Level::Review,
                "macro_skipped",
                "macros with statements that were not carried out",
                skipped,
            ));
        }
    }
    report.items.extend(found);
    report
        .items
        .sort_by(|a, b| b.level.cmp(&a.level).then(a.code.cmp(b.code)));
    Ok(v)
}

fn item(level: Level, code: &'static str, message: &str, at: Vec<String>) -> Item {
    Item {
        level,
        code,
        message: message.to_string(),
        at,
    }
}

fn vba_project(path: &str) -> Result<Vec<(String, parser::Program)>, String> {
    let mut project = Vec::new();
    for module in reader::read_vba_modules(path)? {
        // Modules that do not parse are already reported.
        let Ok(mut program) = parser::parse_with_span(&module.source) else {
            continue;
        };
        if module.kind == reader::VbaModuleKind::Class {
            program.is_class_module = true;
            program.class_fields.append(&mut program.module_variables);
        }
        project.push((module.name, program));
    }
    Ok(project)
}

fn run_macro(
    vm: &mut Vm,
    options: &VerifyOptions,
    project: &[(String, parser::Program)],
    name: &str,
) -> MacroRun {
    let before = vm.skipped_statements().len();
    let result = with_time_limit(options.timeout, |flag| {
        vm.set_cancellation(Some(flag));
        vm.run_sub_multi(project, name)
    });
    let mut skipped: Vec<String> = vm
        .skipped_statements()
        .iter()
        .skip(before)
        .map(|s| s.reason.to_string())
        .collect();
    skipped.dedup();
    MacroRun {
        name: name.to_string(),
        error: result.err(),
        skipped,
    }
}

/// One formula cell of the file.
struct Formula {
    sheet: usize,
    at: (u32, u32),
    refs: Vec<(usize, Area)>,
    plain_reference: bool,
    volatile: bool,
}

type Area = ((u32, u32), (u32, u32));

/// The cells a formula names, on the sheets of the workbook.
fn references(expr: &FormulaExpr, host: usize, names: &[String], out: &mut Vec<(usize, Area)>) {
    let sheet_of = |sheet: &Option<formula::SheetQualifier>| match sheet {
        None => Some(host),
        Some(q) => names
            .iter()
            .position(|n| n.to_lowercase() == q.normalized_name.to_lowercase()),
    };
    match expr {
        FormulaExpr::CellRef {
            row, col, sheet, ..
        } => out.extend(sheet_of(sheet).map(|s| (s, ((*row, *col), (*row, *col))))),
        FormulaExpr::Range {
            r1,
            c1,
            r2,
            c2,
            sheet,
            ..
        } => out.extend(sheet_of(sheet).map(|s| {
            let area = ((*r1.min(r2), *c1.min(c2)), (*r1.max(r2), *c1.max(c2)));
            (s, area)
        })),
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            references(lhs, host, names, out);
            references(rhs, host, names, out);
        }
        FormulaExpr::UnaryMinus(inner) => references(inner, host, names, out),
        FormulaExpr::FuncCall { args, .. } => {
            args.iter().for_each(|a| references(a, host, names, out));
        }
        FormulaExpr::Call { callee, args } => {
            references(callee, host, names, out);
            args.iter().for_each(|a| references(a, host, names, out));
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted => {}
    }
}

/// Whether one of `cells` lies in one of the references.
fn refers_to(refs: &[(usize, Area)], cells: &[BTreeSet<(u32, u32)>]) -> bool {
    refs.iter().any(|&(sheet, ((r1, c1), (r2, c2)))| {
        cells[sheet]
            .range((r1, 0)..=(r2, u32::MAX))
            .any(|&(_, col)| (c1..=c2).contains(&col))
    })
}

fn compare_formulas(
    vm: &mut Vm,
    sheets: &[reader::WorkbookSheet],
    v: &mut Verification,
) -> Result<(), String> {
    let names: Vec<String> = sheets.iter().map(|s| s.name.clone()).collect();
    let mut formulas = Vec::new();
    for (index, sheet) in sheets.iter().enumerate() {
        let mut cells: Vec<_> = sheet.formulas.iter().collect();
        cells.sort_by_key(|(at, _)| **at);
        for (&at, text) in cells {
            let upper = text.to_ascii_uppercase();
            let mut refs = Vec::new();
            let mut plain_reference = false;
            if let Ok(expr) = formula::parse(text) {
                plain_reference = matches!(expr, FormulaExpr::CellRef { .. });
                references(&expr, index, &names, &mut refs);
            }
            formulas.push(Formula {
                sheet: index,
                at,
                refs,
                plain_reference,
                volatile: VOLATILE.iter().any(|f| upper.contains(f)),
            });
        }
    }
    // What follows a volatile formula cannot be expected again either.
    let mut moving = vec![BTreeSet::new(); sheets.len()];
    for f in formulas.iter().filter(|f| f.volatile) {
        moving[f.sheet].insert(f.at);
    }
    loop {
        let mut grew = false;
        for f in &formulas {
            if !moving[f.sheet].contains(&f.at) && refers_to(&f.refs, &moving) {
                grew |= moving[f.sheet].insert(f.at);
            }
        }
        if !grew {
            break;
        }
    }

    let mut wrong = vec![BTreeSet::new(); sheets.len()];
    let mut differing = Vec::new();
    let mut active = usize::MAX;
    for f in &formulas {
        let sheet = &sheets[f.sheet];
        let (row, col) = f.at;
        let text = &sheet.formulas[&f.at];
        if f.sheet != active {
            vm.set_active_sheet(&sheet.name)?;
            active = f.sheet;
        }
        let saved = sheet.cells.get(&f.at).map(saved_value);
        let unreadable =
            formula::parse(text).is_err() && !vm.parses_with_tables(&sheet.name, row, text);
        let Some(saved) = saved.filter(|_| !unreadable && !moving[f.sheet].contains(&f.at)) else {
            v.not_checked += 1;
            continue;
        };
        v.compared += 1;
        let calculated = vm.get_cell(row, col);
        if !same(&saved, &calculated) {
            wrong[f.sheet].insert(f.at);
            differing.push((f, saved, calculated));
        }
    }
    v.mismatched = differing.len();
    for (f, saved, calculated) in differing {
        let sheet = &sheets[f.sheet];
        let text = sheet.formulas[&f.at].trim_start_matches('=');
        let close = matches!((number(&saved), number(&calculated)), (Some(a), Some(b))
            if (a - b).abs() <= 1e-6 * a.abs().max(b.abs()));
        let cause = if refers_to(&f.refs, &wrong) {
            "propagated"
        } else if text.contains(".xls") || text.starts_with('[') || text.contains("'[") {
            "external"
        } else if matches!(&calculated, Variant::Error(e) if e.to_string() == "#NAME?") {
            "unsupported"
        } else if close {
            "rounding"
        } else if f.plain_reference
            && f.refs
                .iter()
                .any(|&(s, ((row, col), _))| !sheets[s].formulas.contains_key(&(row, col)))
        {
            // A bare reference to a constant can only differ if the file was
            // saved without being recalculated.
            "stale"
        } else {
            "unexplained"
        };
        *v.causes.entry(cause).or_insert(0) += 1;
        if v.mismatches.len() < KEPT_MISMATCHES {
            v.mismatches.push(Mismatch {
                cause,
                cell: cell_name(&sheet.name, f.at.0, f.at.1),
                formula: format!("={text}"),
                saved: show(&saved),
                calculated: show(&calculated),
            });
        }
    }
    Ok(())
}

/// Every cell of Excel's copy, and every filled cell elixcee has besides.
fn compare_output(vm: &mut Vm, expected: &str) -> Result<OutputComparison, String> {
    let theirs = reader::read_workbook(expected)?;
    vm.set_cancellation(None);
    vm.recalculate_all_with_spills()?;
    let mut out = OutputComparison::default();
    let differ = |out: &mut OutputComparison, cell: String, saved, calculated| {
        out.differ += 1;
        if out.mismatches.len() < KEPT_MISMATCHES {
            out.mismatches.push(Mismatch {
                cause: "output",
                cell,
                formula: String::new(),
                saved,
                calculated,
            });
        }
    };
    let ours = vm.sheet_names();
    for name in &ours {
        if !theirs.iter().any(|s| s.name.eq_ignore_ascii_case(name))
            && vm
                .get_sheet_cells(name)
                .is_some_and(|c| c.values().any(|c| c.value != Variant::Empty))
        {
            differ(
                &mut out,
                name.clone(),
                "(no sheet)".into(),
                "a sheet".into(),
            );
        }
    }
    for sheet in &theirs {
        let Some(name) = ours.iter().find(|n| n.eq_ignore_ascii_case(&sheet.name)) else {
            differ(
                &mut out,
                sheet.name.clone(),
                "a sheet".into(),
                "(no sheet)".into(),
            );
            continue;
        };
        let cells = vm.get_sheet_cells(name);
        let at: BTreeSet<(u32, u32)> = sheet
            .cells
            .keys()
            .copied()
            .chain(cells.into_iter().flat_map(|c| c.keys().copied()))
            .collect();
        for at in at {
            if sheet.formulas.get(&at).is_some_and(|text| {
                let upper = text.to_ascii_uppercase();
                VOLATILE.iter().any(|f| upper.contains(f))
            }) {
                continue;
            }
            let saved = sheet.cells.get(&at).map_or(Variant::Empty, saved_value);
            let calculated = cells
                .and_then(|c| c.get(&at))
                .map_or(Variant::Empty, |c| c.value.clone());
            if saved == Variant::Empty && calculated == Variant::Empty {
                continue;
            }
            out.compared += 1;
            if !same(&saved, &calculated) {
                differ(
                    &mut out,
                    cell_name(name, at.0, at.1),
                    show(&saved),
                    show(&calculated),
                );
            }
        }
    }
    Ok(out)
}

/// Where the number formats, merges and hidden rows and columns after the
/// macros differ from Excel's copy.
fn compare_layout(ours: &mut Vm, theirs: &mut Vm) -> Vec<String> {
    let report = crate::analysis::diff(theirs, ours);
    report
        .changes
        .iter()
        .filter(|c| match c.kind {
            // A date written by a macro gets its format when it is saved.
            "number_format" => c.after.is_some(),
            "merge" | "row_hidden" | "column_hidden" => true,
            _ => false,
        })
        .map(|c| format!("{} {}!{}", c.kind, c.sheet, c.at))
        .take(KEPT_MISMATCHES)
        .collect()
}

fn saved_value(cell: &reader::SheetCell) -> Variant {
    match cell {
        reader::SheetCell::Integer(n) => Variant::Integer(*n),
        reader::SheetCell::Float(n) => Variant::Float(*n),
        reader::SheetCell::Str(s) => Variant::Str(s.clone()),
        reader::SheetCell::Bool(b) => Variant::Boolean(*b),
        reader::SheetCell::Error(e) => Variant::Error(e.clone()),
    }
}

fn number(value: &Variant) -> Option<f64> {
    match value {
        Variant::Integer(n) => Some(*n as f64),
        Variant::Float(n) => Some(*n),
        Variant::Currency(n) => Some(*n as f64 / 10_000.0),
        Variant::Date(n) => Some(*n as f64),
        _ => None,
    }
}

/// Excel shows 15 digits, so the last ones are not compared.
fn same(saved: &Variant, calculated: &Variant) -> bool {
    match (number(saved), number(calculated)) {
        (Some(a), Some(b)) => (a - b).abs() <= 1e-9 * a.abs().max(b.abs()).max(1.0),
        _ => match (saved, calculated) {
            (Variant::Str(a), Variant::Empty) => a.to_string().is_empty(),
            _ => show(saved) == show(calculated),
        },
    }
}

fn show(value: &Variant) -> String {
    match value {
        Variant::Str(s) => format!("\"{s}\""),
        Variant::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::Error(e) => e.to_string(),
        Variant::Empty => "(empty)".to_string(),
        other => number(other).map_or_else(|| format!("{other:?}"), |n| n.to_string()),
    }
}

/// One workbook of a folder.
#[derive(Debug, Clone)]
pub struct Entry {
    pub path: String,
    /// `Err` if the file could not be read.
    pub outcome: Result<Assessment, String>,
}

impl Entry {
    pub fn verdict(&self) -> &'static str {
        self.outcome.as_ref().map_or("unreadable", |a| a.verdict())
    }
}

const WORKBOOK_EXTENSIONS: [&str; 7] = ["xlsx", "xlsm", "xltx", "xltm", "xlsb", "xls", "ods"];

fn workbooks_under(dir: &Path, out: &mut Vec<PathBuf>) -> Result<(), String> {
    let entries =
        std::fs::read_dir(dir).map_err(|e| format!("cannot read '{}': {e}", dir.display()))?;
    for entry in entries.flatten() {
        let path = entry.path();
        // Links are not followed, so a loop cannot occur.
        let Ok(kind) = entry.file_type() else {
            continue;
        };
        if kind.is_dir() {
            // An unreadable subfolder does not stop the others.
            let _ = workbooks_under(&path, out);
        } else if kind.is_file()
            && !entry.file_name().to_string_lossy().starts_with("~$")
            && path.extension().and_then(|e| e.to_str()).is_some_and(|e| {
                WORKBOOK_EXTENSIONS
                    .iter()
                    .any(|w| e.eq_ignore_ascii_case(w))
            })
        {
            out.push(path);
        }
    }
    Ok(())
}

/// Report on every workbook under `dir`, subfolders included.
pub fn assess_directory(dir: &str, verify: Option<&VerifyOptions>) -> Result<Vec<Entry>, String> {
    let mut paths = Vec::new();
    workbooks_under(Path::new(dir), &mut paths)?;
    paths.sort();
    Ok(paths
        .into_iter()
        .map(|path| {
            let path = path.to_string_lossy().into_owned();
            // A file that trips a bug must not lose the others' results.
            let outcome = std::panic::catch_unwind(|| assess(&path, verify))
                .unwrap_or_else(|_| Err("elixcee stopped while reading this file".to_string()));
            Entry { path, outcome }
        })
        .collect())
}

fn summary(entries: &[Entry]) -> BTreeMap<&'static str, usize> {
    let mut counts = BTreeMap::new();
    for entry in entries {
        *counts.entry(entry.verdict()).or_insert(0) += 1;
    }
    counts
}

pub fn directory_json(entries: &[Entry]) -> String {
    let counts: Vec<String> = summary(entries)
        .iter()
        .map(|(verdict, n)| format!("\"{verdict}\":{n}"))
        .collect();
    let files: Vec<String> = entries
        .iter()
        .map(|entry| {
            let body = match &entry.outcome {
                Ok(a) => format!("\"report\":{}", a.to_json()),
                Err(error) => format!("\"error\":{}", json_string(error)),
            };
            format!("{{\"path\":{},{body}}}", json_string(&entry.path))
        })
        .collect();
    format!(
        "{{\"schema_version\":1,\"summary\":{{{}}},\"files\":[{}]}}",
        counts.join(","),
        files.join(",")
    )
}

pub fn directory_text(entries: &[Entry]) -> String {
    let mut out = format!("{} workbooks\n", entries.len());
    for (verdict, n) in summary(entries) {
        out.push_str(&format!("  {verdict}: {n}\n"));
    }
    out.push('\n');
    for entry in entries {
        out.push_str(&format!("{}: {}", entry.verdict(), entry.path));
        match &entry.outcome {
            Ok(a) => {
                let codes: Vec<&str> = a.report.items.iter().map(|i| i.code).collect();
                if !codes.is_empty() {
                    out.push_str(&format!(" ({})", codes.join(", ")));
                }
            }
            Err(error) => out.push_str(&format!(" ({error})")),
        }
        out.push('\n');
    }
    out
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn plain_verdict(verdict: &str) -> &'static str {
    match verdict {
        "verified" => "Checked against the values Excel saved",
        "ready" => "No obstacle found (not run)",
        "review" => "Worth a look",
        "needs_changes" => "Needs changes",
        "blocked" => "Cannot run without Excel",
        _ => "Could not be read",
    }
}

/// A single HTML page without scripts or outside resources.
pub fn to_html(entries: &[Entry]) -> String {
    let mut out = String::from(
        "<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\">\
         <meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">\
         <title>elixcee migration report</title><style>\
         body{font:15px/1.5 system-ui,sans-serif;margin:2rem auto;max-width:60rem;padding:0 1rem}\
         table{border-collapse:collapse;width:100%;margin:.5rem 0 1rem}\
         th,td{border:1px solid #bbb;padding:.3rem .6rem;text-align:left;vertical-align:top;overflow-wrap:anywhere}\
         .blocked,.unreadable{color:#a40000}.needs_changes{color:#8a4b00}.verified,.ready{color:#056d1f}\
         </style></head><body><h1>Can these workbooks run without Excel?</h1>\n\
         <table><tr><th>Result</th><th>Workbooks</th></tr>\n",
    );
    for (verdict, n) in summary(entries) {
        out.push_str(&format!(
            "<tr><td class=\"{verdict}\">{}</td><td>{n}</td></tr>\n",
            plain_verdict(verdict)
        ));
    }
    out.push_str("</table>\n");
    for entry in entries {
        let verdict = entry.verdict();
        out.push_str(&format!(
            "<h2>{}</h2>\n<p class=\"{verdict}\"><strong>{}</strong></p>\n",
            escape(&entry.path),
            plain_verdict(verdict)
        ));
        let a = match &entry.outcome {
            Ok(a) => a,
            Err(error) => {
                out.push_str(&format!("<p>{}</p>\n", escape(error)));
                continue;
            }
        };
        out.push_str(&format!(
            "<p>{} sheets, {} formulas, {} macro modules, {} procedures</p>\n",
            a.report.sheets, a.report.formulas, a.report.modules, a.report.procedures
        ));
        if !a.report.items.is_empty() {
            out.push_str("<table><tr><th>Found</th><th>What to do</th><th>Where</th></tr>\n");
            for item in &a.report.items {
                let mut at = item.at.iter().take(10).cloned().collect::<Vec<_>>();
                if item.at.len() > 10 {
                    at.push(format!("and {} more", item.at.len() - 10));
                }
                out.push_str(&format!(
                    "<tr><td>{}</td><td>{}</td><td>{}</td></tr>\n",
                    escape(&item.message),
                    escape(fix_hint(item.code)),
                    escape(&at.join(", "))
                ));
            }
            out.push_str("</table>\n");
        }
        if let Some(v) = &a.verification {
            out.push_str(&format!(
                "<p>{} formulas compared with Excel's saved values, {} differ, {} not checked.</p>\n",
                v.compared, v.mismatched, v.not_checked
            ));
            if let Some((matched, covered)) = v.rates() {
                out.push_str(&format!(
                    "<p>{matched:.2}% of compared formulas match; {covered:.2}% of formulas compared.</p>\n"
                ));
            }
            if let Some(o) = &v.output {
                out.push_str(&format!(
                    "<p>Macro output: {} cells compared, {} differ.</p>\n",
                    o.compared, o.differ
                ));
            }
            for line in a.unchecked() {
                out.push_str(&format!("<p>Not checked: {}.</p>\n", escape(&line)));
            }
            if !v.mismatches.is_empty() {
                out.push_str(
                    "<table><tr><th>Cell</th><th>Formula</th><th>Excel</th><th>elixcee</th><th>Why</th></tr>\n",
                );
                for m in &v.mismatches {
                    out.push_str(&format!(
                        "<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>\n",
                        escape(&m.cell),
                        escape(&m.formula),
                        escape(&m.saved),
                        escape(&m.calculated),
                        m.cause
                    ));
                }
                out.push_str("</table>\n");
            }
            for run in &v.macros {
                out.push_str(&format!(
                    "<p>Macro {}: {}</p>\n",
                    escape(&run.name),
                    escape(run.error.as_deref().unwrap_or("ran to the end"))
                ));
            }
        }
    }
    out.push_str("</body></html>\n");
    out
}
