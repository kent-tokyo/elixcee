//! Static analysis for the `elixcee check` subcommand: inspects a `.bas` file
//! without executing it. Deliberately narrow scope — see `tasks/todo.md`
//! Milestone B1/B1.1 for what's included here vs. still deferred and why.

use std::collections::HashSet;

use crate::diagnostics::{SourceLocation, json_string, locate};
use crate::parser::{
    self, CaseMatch, CollectionTarget, Expr, ObjectExpr, ObjectTarget, ParamMode, PathStep,
    Program, SourceSpan, SpannedStmt, Stmt, WithMember, WithTarget,
};
use crate::vm;

/// One static-analysis finding. `severity` "error" means the file can't (or
/// almost certainly won't) run correctly; "info" is a heads-up that doesn't
/// mean anything is broken (e.g. a macro that shows a MsgBox just isn't
/// fully headless).
pub struct Diagnostic {
    pub severity: &'static str,
    pub code: &'static str,
    pub kind: &'static str,
    pub message: String,
    pub location: Option<SourceLocation>,
}

/// Run every check this command currently supports against `source`.
/// `macro_name` is optional — pass `None` to check the file on its own
/// without asserting a particular entrypoint exists.
pub fn run_check(source: &str, file: &str, macro_name: Option<&str>) -> Vec<Diagnostic> {
    run_check_impl(source, file, macro_name, &HashSet::new())
}

/// Like `run_check`, but for one module within a multi-module project
/// (Milestone B2): `other_module_names` is every bare Sub/Function name
/// declared in *other* modules of the same project, so an unqualified call
/// to a name defined elsewhere in the project isn't misreported as
/// undefined (`is_resolvable` only ever sees this one module's own
/// `Program` otherwise). Does not itself check for cross-module name
/// collisions — see `parser::find_cross_module_sub_collisions`/
/// `find_cross_module_func_collisions`, surfaced separately by the caller.
pub fn run_check_in_project(
    source: &str,
    file: &str,
    macro_name: Option<&str>,
    other_module_names: &HashSet<String>,
) -> Vec<Diagnostic> {
    run_check_impl(source, file, macro_name, other_module_names)
}

fn run_check_impl(
    source: &str,
    file: &str,
    macro_name: Option<&str>,
    other_module_names: &HashSet<String>,
) -> Vec<Diagnostic> {
    let mut prog = match parser::parse_with_span(source) {
        Ok(prog) => prog,
        Err(e) => {
            let location = locate(source, file, e.span);
            return vec![Diagnostic {
                severity: "error",
                code: "E2001",
                kind: "parse_error",
                message: e.message,
                location: Some(location),
            }];
        }
    };
    if std::path::Path::new(file)
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("cls"))
    {
        prog.is_class_module = true;
    }

    let mut diags = Vec::new();

    if let Some(name) = macro_name {
        // Mirrors Vm::run_sub's exact lookup: the tokenizer lowercases every
        // identifier at parse time, so `SubDef.name` is always lowercase —
        // comparing against `name.to_lowercase()` reproduces run_sub's
        // case-insensitive match precisely (not just approximately).
        let found =
            !prog.is_class_module && prog.subs.iter().any(|s| s.name == name.to_lowercase());
        if !found {
            diags.push(Diagnostic {
                severity: "error",
                code: "E1002",
                kind: "undefined_sub_or_function",
                message: format!("Sub '{}' not found", name),
                location: None,
            });
        }
    }

    for (reason, span) in &prog.module_diagnostics {
        let (severity, code, kind) = unsupported_diagnostic_kind(reason);
        diags.push(Diagnostic {
            severity,
            code,
            kind,
            message: reason.clone(),
            location: Some(locate(source, file, *span)),
        });
    }

    for sub in &prog.subs {
        let local_names = class_scope_names(&prog, &sub.name, &sub.params, &sub.body);
        walk_body(
            &sub.body,
            &prog,
            &local_names,
            other_module_names,
            source,
            file,
            &mut diags,
        );
    }
    for func in &prog.funcs {
        let local_names = class_scope_names(&prog, &func.name, &func.params, &func.body);
        walk_body(
            &func.body,
            &prog,
            &local_names,
            other_module_names,
            source,
            file,
            &mut diags,
        );
    }
    for property in &prog.properties {
        let local_names =
            class_scope_names(&prog, &property.name, &property.params, &property.body);
        walk_body(
            &property.body,
            &prog,
            &local_names,
            other_module_names,
            source,
            file,
            &mut diags,
        );
    }

    collect_extra_compile_diagnostics(&prog, source, file, &mut diags);

    diags
}

/// External-effecting VBA constructs are intentionally unreachable in the
/// VM. Keep them distinct from ordinary unsupported no-ops so `check` cannot
/// report a macro as clean when it contains a Shell/COM/file-system escape.
fn unsupported_diagnostic_kind(reason: &str) -> (&'static str, &'static str, &'static str) {
    let lower = reason.to_ascii_lowercase();
    let blocked = [
        "shell",
        "createobject",
        "getobject",
        "wscript",
        "filesystemobject",
        "open ",
        "'open'",
        "kill ",
        "'kill'",
    ]
    .iter()
    .any(|needle| lower.contains(needle));
    if blocked {
        ("error", "E1010", "blocked_external_effect")
    } else {
        ("info", "I1002", "unsupported_construct")
    }
}

fn dir_diagnostic(source: &str, file: &str, span: SourceSpan) -> Diagnostic {
    Diagnostic {
        severity: "info",
        code: "I1003",
        kind: "file_system_access",
        message:
            "Dir reads the file system; it fails unless the host allows a directory (--allow-dir)"
                .to_string(),
        location: Some(locate(source, file, span)),
    }
}

/// Every name in scope for one Sub/Function: its own name (for recursion),
/// its parameters, and every variable/array/record name declared or
/// assigned anywhere in its body (VBA scoping is procedure-level, not
/// block-level, so a name introduced inside an `If`/`For` is visible for
/// the whole procedure — this collects across all nesting, not just the
/// top level).
fn local_scope_names(own_name: &str, params: &[String], body: &[SpannedStmt]) -> HashSet<String> {
    let mut names: HashSet<String> = params.iter().cloned().collect();
    names.insert(own_name.to_string());
    collect_declared_names(body, &mut names);
    names
}

fn class_scope_names(
    prog: &Program,
    own_name: &str,
    params: &[String],
    body: &[SpannedStmt],
) -> HashSet<String> {
    let mut names = local_scope_names(own_name, params, body);
    names.extend(prog.module_variables.iter().map(|field| field.name.clone()));
    if prog.is_class_module {
        names.extend(prog.class_fields.iter().map(|field| field.name.clone()));
        names.insert("me".to_string());
    }
    names
}

/// `true` iff `name` resolves to an in-scope variable/array/record, a user
/// Sub, a user Function, or a built-in VBA/WorksheetFunction name — the
/// same places `Vm::run_sub`'s call resolution consults at runtime
/// (`src/vm/mod.rs`), checked here without executing anything. `name` is
/// always already lowercase by the time it reaches here (the tokenizer
/// lowercases every identifier), matching how `prog.subs`/`prog.funcs`/
/// declared names are keyed — no case conversion needed.
///
/// The variable check matters because `arr(i)` and `func(i)` are
/// syntactically identical in this AST (both `Expr::FuncCall` — there's no
/// separate "array index" expression variant), so an indexed read of any
/// local array/variable would otherwise be misreported as a call to an
/// undefined function.
///
/// `other_module_names` is every bare Sub/Function name declared in *other*
/// modules of the same project (empty for a single-file check) — without
/// it, a legitimate unqualified cross-module call would be misreported as
/// undefined, since this function otherwise only sees `prog`'s own module.
/// Whether a bare statement-position name (`Stmt::BareCall`) is a call to
/// one of the program's own procedures rather than an unmodeled statement.
fn is_user_procedure(name: &str, prog: &Program, other_module_names: &HashSet<String>) -> bool {
    prog.subs.iter().any(|s| s.name == name)
        || prog.funcs.iter().any(|f| f.name == name)
        || other_module_names.contains(name)
}

fn is_resolvable(
    name: &str,
    prog: &Program,
    local_names: &HashSet<String>,
    other_module_names: &HashSet<String>,
) -> bool {
    local_names.contains(name)
        || prog.subs.iter().any(|s| s.name == name)
        || prog.funcs.iter().any(|f| f.name == name)
        || other_module_names.contains(name)
        // Parser-only lowerings for built-in Worksheet/Workbook members.
        // They are evaluated directly by `Vm::eval_expr`, not by the VBA
        // builtin registry probed below.
        || matches!(
            name,
            "__worksheet_name"
                | "__worksheet_index"
                | "__worksheet_visible"
                | "__worksheet_codename"
                | "__worksheet_listobjects_count"
                | "__worksheets_count"
                | "__workbooks_count"
                | "__active_workbook_name"
                | "__cell_address"
                | "__columns_address"
                | "__rows_address"
                | "__workbook_name"
                | "__application_run"
                | "__application_calculate"
                | "__application_ontime"
                | "__is_nothing"
                | "__app_setting"
                | "__byval"
                | "__r1c1"
                | "__is_same"
        )
        // `WorksheetFunction.X` / `Application.X`: resolved by the formula
        // engine at run time.
        || name.starts_with("wsf_")
        || name.starts_with("app_")
        || vm::is_known_builtin_function(name)
}

/// Collect every name that a name-introducing statement declares or
/// assigns, recursing into nested bodies. Written as an exhaustive match
/// (no wildcard) — an under-collected name here is a false positive at the
/// call site, exactly the failure mode this feature exists to avoid, so a
/// new `Stmt` variant must be a deliberate decision, not a silent gap.
fn collect_declared_names(body: &[SpannedStmt], names: &mut HashSet<String>) {
    for s in body {
        match &s.stmt {
            Stmt::Assignment { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::CellWrite { .. } => {}
            Stmt::SetCalcMode(_) => {}
            Stmt::SetAppProp { .. } => {}
            Stmt::RangeWrite { .. } => {}
            Stmt::RangeCopy { .. } => {}
            Stmt::RangeObjectCopy { .. }
            | Stmt::ObjectPropertySet { .. }
            | Stmt::ObjectMethod { .. }
            | Stmt::WorkbookMethod { .. } => {}
            Stmt::CollectionAdd { .. } | Stmt::CollectionRemove { .. } => {}
            Stmt::Set { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::RangePaste { .. } => {}
            Stmt::SheetRangePaste { .. } => {}
            Stmt::SheetProtection { .. } => {}
            Stmt::RangeClear { .. } => {}
            Stmt::RangeOffsetWrite { .. } => {}
            Stmt::RangeDelete { .. } => {}
            Stmt::RangeInsert { .. } => {}
            Stmt::RowColDelete { .. } => {}
            Stmt::RowColInsert { .. } => {}
            Stmt::SheetRowColEdit { .. } => {}
            Stmt::RangeSort { .. } => {}
            Stmt::RangeAutoFilter { .. } => {}
            Stmt::RangeName { .. } => {}
            Stmt::SheetCellWrite { .. } => {}
            Stmt::SheetRangeWrite { .. } => {}
            Stmt::SheetPropertySet { .. } | Stmt::SheetActivate { .. } => {}
            Stmt::WithSheet { body, .. } => collect_declared_names(body, names),
            Stmt::SheetsAdd => {}
            Stmt::SheetsDelete { .. } => {}
            Stmt::For { var, body, .. } => {
                names.insert(var.clone());
                collect_declared_names(body, names);
            }
            Stmt::ForEach { var, body, .. } => {
                names.insert(var.clone());
                collect_declared_names(body, names);
            }
            Stmt::If {
                then_body,
                else_body,
                ..
            } => {
                collect_declared_names(then_body, names);
                collect_declared_names(else_body, names);
            }
            Stmt::DoLoop { body, .. } => collect_declared_names(body, names),
            Stmt::SelectCase {
                cases, else_body, ..
            } => {
                for (_, case_body) in cases {
                    collect_declared_names(case_body, names);
                }
                collect_declared_names(else_body, names);
            }
            Stmt::ExitFor | Stmt::ExitDo | Stmt::ExitSub | Stmt::ExitFunction => {}
            Stmt::OnError { .. } => {}
            Stmt::OnErrorGoTo(_) => {}
            Stmt::Label(_) => {}
            Stmt::GoTo(_) => {}
            Stmt::Resume { .. } => {}
            Stmt::CallSub { .. } | Stmt::BareCall { .. } => {}
            Stmt::ObjectMethodCall { .. } => {}
            Stmt::SetObjectMember { .. } => {}
            Stmt::ObjectPropertyLet { .. } => {}
            Stmt::SetObjectArray { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::Dim => {}
            Stmt::StaticDecl { declaration } => {
                collect_declared_names(
                    std::slice::from_ref(&SpannedStmt {
                        stmt: (*declaration.clone()),
                        span: SourceSpan { start: 0, end: 0 },
                        range_addrs: Vec::new(),
                    }),
                    names,
                );
            }
            Stmt::DimBare { var } => {
                names.insert(var.clone());
            }
            Stmt::DimArray { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::ReDim { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::ArrayWrite { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::Erase { .. } => {}
            Stmt::With { target, body } => {
                // A bare-identifier With target names a variable (a UDT
                // record, or a Set-assigned object) — it must stay a
                // "declared name", exactly as the old `WithRecord` arm did,
                // or `check` starts reporting it as undefined.
                if let WithTarget::Var(var) = target {
                    names.insert(var.clone());
                }
                collect_declared_names(body, names);
            }
            Stmt::WithDot { .. } => {}
            Stmt::MsgBox { .. } => {}
            Stmt::DebugPrint { .. } => {}
            Stmt::DebugAssert { .. } => {}
            Stmt::RecordSet { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::DimRecord { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::DimObjectNew { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::DimArrayRecord { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::DimMulti(decls) => {
                for d in decls {
                    match d {
                        Stmt::DimRecord { var, .. }
                        | Stmt::DimObjectNew { var, .. }
                        | Stmt::DimBare { var } => {
                            names.insert(var.clone());
                        }
                        Stmt::DimArray { name, .. } | Stmt::DimArrayRecord { name, .. } => {
                            names.insert(name.clone());
                        }
                        _ => {}
                    }
                }
            }
            Stmt::RecordSetNested { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::ArrayRecordSet { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::RecordPathSet { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::Unsupported { .. } => {}
            Stmt::ErrClear => {}
            Stmt::ErrRaise { .. } => {}
            Stmt::RaiseEvent { .. } | Stmt::HostPropertySet { .. } => {}
            other => debug_assert!(false, "unhandled {other:?}"),
        }
    }
}

/// Every nested `Vec<SpannedStmt>` body directly inside `stmt`, in
/// declaration order — the single source of truth for "which `Stmt`
/// variants carry a nested body", shared by every walker in this module
/// that must not silently under-recurse: `collect_labels`,
/// `check_body_for_compile_errors`, and `collect_extra_compile_diagnostics_body`.
/// (`collect_declared_names`/`walk_body`/`walk_expr` predate this helper and
/// keep their own separate exhaustive matches — not worth the churn of
/// switching already-stable, already-tested code to it.) Exhaustive over
/// every `Stmt` variant (no wildcard): `compile_check_errors` treats a
/// `GoTo`/`On Error GoTo` target `collect_labels` fails to find as a
/// *pre-flight, uncatchable* error that blocks the whole run, so under-
/// recursing here wouldn't just misreport a diagnostic, it would stop a
/// legitimate program from running at all. A new `Stmt` variant with a
/// nested body must be a deliberate addition here, not a silent gap.
fn nested_bodies(stmt: &Stmt) -> Vec<&[SpannedStmt]> {
    match stmt {
        Stmt::WithSheet { body, .. }
        | Stmt::For { body, .. }
        | Stmt::ForEach { body, .. }
        | Stmt::DoLoop { body, .. }
        | Stmt::With { body, .. } => vec![body],
        Stmt::If {
            then_body,
            else_body,
            ..
        } => vec![then_body, else_body],
        Stmt::SelectCase {
            cases, else_body, ..
        } => {
            let mut bodies: Vec<&[SpannedStmt]> = cases.iter().map(|(_, b)| b.as_slice()).collect();
            bodies.push(else_body);
            bodies
        }
        Stmt::Assignment { .. }
        | Stmt::CellWrite { .. }
        | Stmt::SetCalcMode(_)
        | Stmt::SetAppProp { .. }
        | Stmt::RangeWrite { .. }
        | Stmt::RangeCopy { .. }
        | Stmt::RangeObjectCopy { .. }
        | Stmt::ObjectPropertySet { .. }
        | Stmt::ObjectMethod { .. }
        | Stmt::WorkbookMethod { .. }
        | Stmt::CollectionAdd { .. }
        | Stmt::CollectionRemove { .. }
        | Stmt::Set { .. }
        | Stmt::RangePaste { .. }
        | Stmt::SheetRangePaste { .. }
        | Stmt::SheetProtection { .. }
        | Stmt::RangeClear { .. }
        | Stmt::RangeOffsetWrite { .. }
        | Stmt::RangeDelete { .. }
        | Stmt::RangeInsert { .. }
        | Stmt::RowColDelete { .. }
        | Stmt::RowColInsert { .. }
        | Stmt::SheetRowColEdit { .. }
        | Stmt::RangeSort { .. }
        | Stmt::RangeAutoFilter { .. }
        | Stmt::RangeName { .. }
        | Stmt::SheetCellWrite { .. }
        | Stmt::SheetRangeWrite { .. }
        | Stmt::SheetPropertySet { .. }
        | Stmt::SheetActivate { .. }
        | Stmt::SheetsAdd
        | Stmt::SheetsDelete { .. }
        | Stmt::ExitFor
        | Stmt::ExitDo
        | Stmt::ExitSub
        | Stmt::ExitFunction
        | Stmt::OnError { .. }
        | Stmt::OnErrorGoTo(_)
        | Stmt::GoTo(_)
        | Stmt::Label(_)
        | Stmt::Resume { .. }
        | Stmt::CallSub { .. }
        | Stmt::BareCall { .. }
        | Stmt::ObjectMethodCall { .. }
        | Stmt::SetObjectMember { .. }
        | Stmt::ObjectPropertyLet { .. }
        | Stmt::SetObjectArray { .. }
        | Stmt::Dim
        | Stmt::StaticDecl { .. }
        | Stmt::DimBare { .. }
        | Stmt::DimArray { .. }
        | Stmt::ReDim { .. }
        | Stmt::ArrayWrite { .. }
        | Stmt::Erase { .. }
        | Stmt::WithDot { .. }
        | Stmt::MsgBox { .. }
        | Stmt::DebugPrint { .. }
        | Stmt::DebugAssert { .. }
        | Stmt::RecordSet { .. }
        | Stmt::DimRecord { .. }
        | Stmt::DimObjectNew { .. }
        | Stmt::DimArrayRecord { .. }
        | Stmt::DimMulti(_)
        | Stmt::RecordSetNested { .. }
        | Stmt::ArrayRecordSet { .. }
        | Stmt::RecordPathSet { .. }
        | Stmt::ArrayElementType { .. }
        | Stmt::Unsupported { .. }
        | Stmt::ErrClear
        | Stmt::ErrRaise { .. }
        | Stmt::RaiseEvent { .. }
        | Stmt::HostPropertySet { .. } => vec![],
        _ => {
            debug_assert!(false, "unhandled {stmt:?}");
            Vec::new()
        }
    }
}

/// Every label declared anywhere in a Sub/Function body (VBA `GoTo`/`On
/// Error GoTo` scope is the whole procedure, not just the current block —
/// same reasoning as `local_scope_names` collecting across all nesting, not
/// just the top level).
fn collect_labels(body: &[SpannedStmt], labels: &mut HashSet<String>) {
    for s in body {
        if let Stmt::Label(name) = &s.stmt {
            labels.insert(name.clone());
        }
        for nested in nested_bodies(&s.stmt) {
            collect_labels(nested, labels);
        }
    }
}

/// The index expressions of a record path.
fn path_indices(path: &[PathStep]) -> impl Iterator<Item = &Expr> {
    path.iter().flat_map(|step| match step {
        PathStep::Index(args) => args.as_slice(),
        _ => &[],
    })
}

/// Every `Expr::FuncCall` reachable from `expr`, including `expr` itself —
/// used by `compile_check_errors` to find calls buried inside a larger
/// expression (`Foo(Bar(1))`), not just ones that are a whole statement's
/// value on their own. Not exhaustive over every `Expr` variant the way
/// `collect_declared_names`/`collect_labels` are: missing a rare nested
/// container here only means `compile_check_errors` fails to catch that one
/// case early — it still surfaces as a normal runtime error later (the
/// existing, pre-this-phase behavior), not a false positive, so the lower
/// rigor bar is safe.
fn collect_func_calls<'a>(expr: &'a Expr, out: &mut Vec<&'a Expr>) {
    if let Expr::FuncCall { args, .. } = expr {
        out.push(expr);
        for a in args {
            collect_func_calls(a, out);
        }
        return;
    }
    match expr {
        Expr::BinOp { lhs, rhs, .. } => {
            collect_func_calls(lhs, out);
            collect_func_calls(rhs, out);
        }
        Expr::UnaryMinus(e) | Expr::UnaryNot(e) => collect_func_calls(e, out),
        Expr::CellRead { row, col } => {
            collect_func_calls(row, out);
            collect_func_calls(col, out);
        }
        Expr::RangeOffsetRead {
            row_off, col_off, ..
        } => {
            collect_func_calls(row_off, out);
            collect_func_calls(col_off, out);
        }
        Expr::CellsFind {
            what, match_case, ..
        } => {
            collect_func_calls(what, out);
            if let Some(match_case) = match_case {
                collect_func_calls(match_case, out);
            }
        }
        Expr::SheetCellRead { sheet, row, col } => {
            collect_func_calls(sheet, out);
            collect_func_calls(row, out);
            collect_func_calls(col, out);
        }
        Expr::SheetRangeRead { sheet, .. } => collect_func_calls(sheet, out),
        Expr::WorkbookQualifiedSheet { workbook, sheet } => {
            collect_func_calls(workbook, out);
            collect_func_calls(sheet, out);
        }
        Expr::CellsEndProp { row, col, .. } => {
            collect_func_calls(row, out);
            collect_func_calls(col, out);
        }
        Expr::ArrayRecordGet { indices, .. } => {
            for i in indices {
                collect_func_calls(i, out);
            }
        }
        Expr::ElementAt { base, indices } => {
            collect_func_calls(base, out);
            for i in indices {
                collect_func_calls(i, out);
            }
        }
        Expr::RecordPathGet { path, .. } => {
            for i in path_indices(path) {
                collect_func_calls(i, out);
            }
        }
        Expr::CollectionItem { index, .. } => collect_func_calls(index, out),
        Expr::ObjectMethodCall { args, .. } => {
            for arg in args {
                collect_func_calls(arg, out);
            }
        }
        Expr::ObjectRead { object, args, .. } => {
            let mut parts = Vec::new();
            collect_object_exprs(object, &mut parts);
            parts.extend(args);
            for arg in parts {
                collect_func_calls(arg, out);
            }
        }
        _ => {}
    }
}

/// `Some(params.len())` iff `name` resolves to a Sub or Function declared in
/// `prog` itself (not shadowed by a local variable/array/param — mirroring
/// `is_resolvable`'s own local-first precedence). `None` for a local name, a
/// cross-module call, or a builtin — `compile_check_errors`'s argument-count
/// check only fires when the callee's own declared arity is actually known,
/// which this project only tracks for a Sub/Function defined in the same
/// module being checked.
fn resolved_user_proc_arg_bounds(
    name: &str,
    prog: &Program,
    local_names: &HashSet<String>,
) -> Option<(usize, Option<usize>)> {
    if local_names.contains(name) {
        return None;
    }
    if let Some(s) = prog.subs.iter().find(|s| s.name == name) {
        return Some(param_arg_bounds(&s.param_modes, s.params.len()));
    }
    if let Some(f) = prog.funcs.iter().find(|f| f.name == name) {
        return Some(param_arg_bounds(&f.param_modes, f.params.len()));
    }
    None
}

fn param_arg_bounds(modes: &[ParamMode], param_count: usize) -> (usize, Option<usize>) {
    let required = modes
        .iter()
        .filter(|mode| {
            !matches!(
                *mode,
                ParamMode::OptionalByRef(_) | ParamMode::OptionalByVal(_) | ParamMode::ParamArray
            )
        })
        .count();
    let max = if modes
        .iter()
        .any(|mode| matches!(mode, ParamMode::ParamArray))
    {
        None
    } else {
        Some(param_count)
    };
    (required, max)
}

fn argument_count_matches(count: usize, bounds: (usize, Option<usize>)) -> bool {
    count >= bounds.0 && bounds.1.is_none_or(|max| count <= max)
}

fn format_arg_bounds(bounds: (usize, Option<usize>)) -> String {
    match bounds.1 {
        Some(max) if max == bounds.0 => max.to_string(),
        Some(max) => format!("{}..{}", bounds.0, max),
        None => format!("{} or more", bounds.0),
    }
}

/// The subset of this module's own findings that are genuine VBA
/// *compile*-time errors — real VBA refuses to run a macro at all when one
/// of these is present anywhere in the project, and (being compile, not
/// runtime, errors) none of them can be trapped by `On Error`.
/// `Vm::run_sub`/`run_sub_multi` call this once per invocation, over the
/// whole program, before executing any statement — which is what makes
/// "uncatchable by `On Error`" true for free: the check runs before any
/// `On Error` statement has had a chance to take effect.
///
/// Checks exactly three things, chosen because each is syntactically
/// decidable without the type inference a real VBA compiler needs:
/// - an undefined Sub/Function call (reuses `is_resolvable`, the same logic
///   `run_check`'s own E1002 diagnostic already uses);
/// - an argument-count mismatch against a same-module callee's own declared
///   arity (`resolved_user_proc_arity` — cross-module calls aren't checked,
///   since this function only ever sees one module's own `Program`);
/// - a `GoTo`/`On Error GoTo` target that isn't a label anywhere in the
///   same procedure.
///
/// Returns the first violation found (message, span), walking `prog.subs`
/// then `prog.funcs` in declaration order, each depth-first through nested
/// blocks — deterministic, but the order carries no severity meaning.
///
/// Deliberately omits the fourth item from this phase's own spec, "invalid
/// assignment target": `name(args) = value` parses unconditionally as
/// `Stmt::ArrayWrite` (see `parse_ident_stmt`) regardless of whether `name`
/// is a real declared array or (invalidly) a Function name — telling those
/// apart isn't syntactically decidable without the type-inference this
/// project stays out of by design.
pub fn compile_check_errors(
    prog: &Program,
    other_module_names: &HashSet<String>,
) -> Option<(String, SourceSpan)> {
    for sub in &prog.subs {
        let local_names = class_scope_names(prog, &sub.name, &sub.params, &sub.body);
        let mut labels = HashSet::new();
        collect_labels(&sub.body, &mut labels);
        if let Some(v) = check_body_for_compile_errors(
            &sub.body,
            prog,
            &local_names,
            other_module_names,
            &labels,
        ) {
            return Some(v);
        }
    }
    for func in &prog.funcs {
        let local_names = class_scope_names(prog, &func.name, &func.params, &func.body);
        let mut labels = HashSet::new();
        collect_labels(&func.body, &mut labels);
        if let Some(v) = check_body_for_compile_errors(
            &func.body,
            prog,
            &local_names,
            other_module_names,
            &labels,
        ) {
            return Some(v);
        }
    }
    for property in &prog.properties {
        let local_names = class_scope_names(prog, &property.name, &property.params, &property.body);
        let mut labels = HashSet::new();
        collect_labels(&property.body, &mut labels);
        if let Some(v) = check_body_for_compile_errors(
            &property.body,
            prog,
            &local_names,
            other_module_names,
            &labels,
        ) {
            return Some(v);
        }
    }
    None
}

/// Strict-profile companion to `compile_check_errors`. When a module declares
/// `Option Explicit`, reject reads of names that are neither procedure
/// parameters, explicit `Dim` declarations, nor known built-ins. The normal
/// compatibility profile deliberately keeps implicit variables enabled.
pub fn compile_check_errors_strict(
    prog: &Program,
    other_module_names: &HashSet<String>,
) -> Option<(String, SourceSpan)> {
    if !prog.option_explicit {
        return None;
    }
    for sub in &prog.subs {
        let declared = explicit_scope_names(&sub.name, &sub.params, &sub.body, prog);
        if let Some((name, span)) =
            strict_undeclared_in_body(&sub.body, &declared, prog, other_module_names)
        {
            return Some((
                format!(
                    "Variable '{}' used without declaration under Option Explicit",
                    name
                ),
                span,
            ));
        }
    }
    for func in &prog.funcs {
        let declared = explicit_scope_names(&func.name, &func.params, &func.body, prog);
        if let Some((name, span)) =
            strict_undeclared_in_body(&func.body, &declared, prog, other_module_names)
        {
            return Some((
                format!(
                    "Variable '{}' used without declaration under Option Explicit",
                    name
                ),
                span,
            ));
        }
    }
    for property in &prog.properties {
        let declared = explicit_scope_names(&property.name, &property.params, &property.body, prog);
        if let Some((name, span)) =
            strict_undeclared_in_body(&property.body, &declared, prog, other_module_names)
        {
            return Some((
                format!(
                    "Variable '{}' used without declaration under Option Explicit",
                    name
                ),
                span,
            ));
        }
    }
    None
}

fn explicit_scope_names(
    own_name: &str,
    params: &[String],
    body: &[SpannedStmt],
    prog: &Program,
) -> HashSet<String> {
    let mut names: HashSet<String> = params.iter().cloned().collect();
    names.insert(own_name.to_string());
    names.extend(prog.module_variables.iter().map(|field| field.name.clone()));
    if prog.is_class_module {
        names.extend(prog.class_fields.iter().map(|field| field.name.clone()));
        names.insert("me".to_string());
    }
    collect_explicit_declarations(body, &mut names);
    names
}

fn collect_explicit_declarations(body: &[SpannedStmt], names: &mut HashSet<String>) {
    for statement in body {
        match &statement.stmt {
            Stmt::DimBare { var }
            | Stmt::DimRecord { var, .. }
            | Stmt::DimObjectNew { var, .. } => {
                names.insert(var.clone());
            }
            Stmt::DimArray { name, .. } | Stmt::DimArrayRecord { name, .. } => {
                names.insert(name.clone());
            }
            Stmt::DimMulti(declarations) => {
                let spanned = declarations_as_spanned(declarations);
                collect_explicit_declarations(&spanned, names);
            }
            Stmt::WithSheet { body, .. }
            | Stmt::For { body, .. }
            | Stmt::ForEach { body, .. }
            | Stmt::DoLoop { body, .. }
            | Stmt::With { body, .. } => collect_explicit_declarations(body, names),
            Stmt::If {
                then_body,
                else_body,
                ..
            } => {
                collect_explicit_declarations(then_body, names);
                collect_explicit_declarations(else_body, names);
            }
            Stmt::SelectCase {
                cases, else_body, ..
            } => {
                for (_, case_body) in cases {
                    collect_explicit_declarations(case_body, names);
                }
                collect_explicit_declarations(else_body, names);
            }
            _ => {}
        }
    }
}

// `DimMulti` stores statements without spans. They are declarations only, so
// a temporary empty span is sufficient for this name collector.
fn declarations_as_spanned(declarations: &[Stmt]) -> Vec<SpannedStmt> {
    declarations
        .iter()
        .cloned()
        .map(|stmt| SpannedStmt {
            stmt,
            span: SourceSpan { start: 0, end: 0 },
            range_addrs: Vec::new(),
        })
        .collect()
}

fn strict_undeclared_in_body(
    body: &[SpannedStmt],
    declared: &HashSet<String>,
    prog: &Program,
    other_module_names: &HashSet<String>,
) -> Option<(String, SourceSpan)> {
    for statement in body {
        let assigned_name = match &statement.stmt {
            Stmt::Assignment { var, .. }
            | Stmt::Set { var, .. }
            | Stmt::ArrayWrite { name: var, .. }
            | Stmt::RecordSet { var, .. }
            | Stmt::RecordSetNested { var, .. }
            | Stmt::ArrayRecordSet { name: var, .. }
            | Stmt::RecordPathSet { var, .. }
            | Stmt::For { var, .. }
            | Stmt::ForEach { var, .. } => Some(var.as_str()),
            _ => None,
        };
        if let Some(name) = assigned_name
            && !declared.contains(name)
            && !prog.subs.iter().any(|sub| sub.name == name)
            && !prog.funcs.iter().any(|func| func.name == name)
            && !other_module_names.contains(name)
        {
            return Some((name.to_string(), statement.span));
        }
        let mut expressions = Vec::new();
        collect_stmt_exprs(&statement.stmt, &mut expressions);
        expressions.extend(&statement.range_addrs);
        for expression in expressions {
            if let Some(name) = find_undeclared_var(expression, declared, prog, other_module_names)
            {
                return Some((name.to_string(), statement.span));
            }
        }
        for nested in nested_bodies(&statement.stmt) {
            if let Some(found) =
                strict_undeclared_in_body(nested, declared, prog, other_module_names)
            {
                return Some(found);
            }
        }
    }
    None
}

fn find_undeclared_var<'a>(
    expression: &'a Expr,
    declared: &HashSet<String>,
    prog: &Program,
    other_module_names: &HashSet<String>,
) -> Option<&'a str> {
    let known = |name: &str| {
        declared.contains(name)
            || prog.subs.iter().any(|sub| sub.name == name)
            || prog.funcs.iter().any(|func| func.name == name)
            || other_module_names.contains(name)
            || vm::is_known_builtin_function(name)
            || matches!(
                name,
                "true" | "false" | "null" | "empty" | "nothing" | "date" | "now" | "time"
            )
    };
    match expression {
        Expr::Var(name) => (!known(name)).then_some(name.as_str()),
        Expr::WithRangeAddrs { addrs, expr } => addrs
            .iter()
            .chain(std::iter::once(expr.as_ref()))
            .find_map(|part| find_undeclared_var(part, declared, prog, other_module_names)),
        Expr::NamedArg { value, .. } | Expr::UnaryMinus(value) | Expr::UnaryNot(value) => {
            find_undeclared_var(value, declared, prog, other_module_names)
        }
        Expr::BinOp { lhs, rhs, .. } => {
            find_undeclared_var(lhs, declared, prog, other_module_names)
                .or_else(|| find_undeclared_var(rhs, declared, prog, other_module_names))
        }
        Expr::CellRead { row, col }
        | Expr::SheetCellRead { row, col, .. }
        | Expr::CellsEndProp { row, col, .. } => {
            find_undeclared_var(row, declared, prog, other_module_names)
                .or_else(|| find_undeclared_var(col, declared, prog, other_module_names))
        }
        Expr::FuncCall { args, .. } => args
            .iter()
            .find_map(|arg| find_undeclared_var(arg, declared, prog, other_module_names)),
        Expr::ObjectMethodCall { target, args, .. } => {
            let receiver = match target {
                ObjectTarget::Variable(name) => (!known(name)).then_some(name.as_str()),
                ObjectTarget::CurrentWith => None,
            };
            receiver.or_else(|| {
                args.iter()
                    .find_map(|arg| find_undeclared_var(arg, declared, prog, other_module_names))
            })
        }
        Expr::ObjectRead { object, args, .. } => {
            let mut parts = Vec::new();
            collect_object_exprs(object, &mut parts);
            parts.extend(args);
            parts
                .into_iter()
                .find_map(|arg| find_undeclared_var(arg, declared, prog, other_module_names))
        }
        Expr::RangeOffsetRead {
            row_off, col_off, ..
        } => find_undeclared_var(row_off, declared, prog, other_module_names)
            .or_else(|| find_undeclared_var(col_off, declared, prog, other_module_names)),
        Expr::CellsFind {
            what, match_case, ..
        } => find_undeclared_var(what, declared, prog, other_module_names).or_else(|| {
            match_case
                .as_deref()
                .and_then(|expr| find_undeclared_var(expr, declared, prog, other_module_names))
        }),
        Expr::SheetRangeRead { sheet, .. } => {
            find_undeclared_var(sheet, declared, prog, other_module_names)
        }
        Expr::WorkbookQualifiedSheet { workbook, sheet } => {
            find_undeclared_var(workbook, declared, prog, other_module_names)
                .or_else(|| find_undeclared_var(sheet, declared, prog, other_module_names))
        }
        Expr::CollectionItem { target, index } => {
            let receiver = match target {
                CollectionTarget::Variable(name) => (!known(name)).then_some(name.as_str()),
                CollectionTarget::CurrentWith => None,
            };
            receiver.or_else(|| find_undeclared_var(index, declared, prog, other_module_names))
        }
        Expr::ArrayRecordGet { name, indices, .. } => {
            (!known(name)).then_some(name.as_str()).or_else(|| {
                indices.iter().find_map(|index| {
                    find_undeclared_var(index, declared, prog, other_module_names)
                })
            })
        }
        Expr::ElementAt { base, indices } => std::iter::once(base.as_ref())
            .chain(indices)
            .find_map(|expr| find_undeclared_var(expr, declared, prog, other_module_names)),
        Expr::RecordPathGet { var, path } => (!known(var)).then_some(var.as_str()).or_else(|| {
            path_indices(path)
                .find_map(|index| find_undeclared_var(index, declared, prog, other_module_names))
        }),
        Expr::Integer(_)
        | Expr::Float(_)
        | Expr::Str(_)
        | Expr::Bool(_)
        | Expr::OmittedArg
        | Expr::RangeRead { .. }
        | Expr::RowsCount
        | Expr::ColsCount
        | Expr::ActiveSheetRef
        | Expr::WithDot(_)
        | Expr::ErrNumber
        | Expr::ErrDescription
        | Expr::ErrSource
        | Expr::ErrHelpFile
        | Expr::ErrHelpContext => None,
        Expr::ObjectVarSheet(name) | Expr::IsNothing(name) => {
            (!known(name)).then_some(name.as_str())
        }
        Expr::RecordGet { var, .. } | Expr::RecordGetNested { var, .. } => {
            (!known(var)).then_some(var.as_str())
        }
        _ => {
            debug_assert!(false, "unhandled {expression:?}");
            None
        }
    }
}

fn check_body_for_compile_errors(
    body: &[SpannedStmt],
    prog: &Program,
    local_names: &HashSet<String>,
    other_module_names: &HashSet<String>,
    labels: &HashSet<String>,
) -> Option<(String, SourceSpan)> {
    for s in body {
        match &s.stmt {
            Stmt::GoTo(label)
            | Stmt::Resume {
                label: Some(label), ..
            } if !labels.contains(label) => {
                let jump = if matches!(s.stmt, Stmt::Resume { .. }) {
                    "Resume"
                } else {
                    "GoTo"
                };
                return Some((format!("{jump}: label '{label}' not found"), s.span));
            }
            Stmt::OnErrorGoTo(label) if !labels.contains(label) => {
                return Some((
                    format!("On Error GoTo: label '{}' not found", label),
                    s.span,
                ));
            }
            Stmt::BareCall { name, args } if is_user_procedure(name, prog, other_module_names) => {
                if let Some(bounds) = resolved_user_proc_arg_bounds(name, prog, local_names)
                    && !argument_count_matches(args.len(), bounds)
                {
                    return Some((
                        format!(
                            "'{}' expects {} argument(s), got {}",
                            name,
                            format_arg_bounds(bounds),
                            args.len()
                        ),
                        s.span,
                    ));
                }
            }
            Stmt::CallSub { name, args } => {
                if !is_resolvable(name, prog, local_names, other_module_names) {
                    return Some((format!("Sub/Function '{}' not found", name), s.span));
                }
                if let Some(bounds) = resolved_user_proc_arg_bounds(name, prog, local_names)
                    && !argument_count_matches(args.len(), bounds)
                {
                    return Some((
                        format!(
                            "'{}' expects {} argument(s), got {}",
                            name,
                            format_arg_bounds(bounds),
                            args.len()
                        ),
                        s.span,
                    ));
                }
            }
            _ => {}
        }

        let mut exprs = Vec::new();
        collect_stmt_exprs(&s.stmt, &mut exprs);
        exprs.extend(&s.range_addrs);
        for e in exprs {
            let mut calls = Vec::new();
            collect_func_calls(e, &mut calls);
            for call in calls {
                let Expr::FuncCall { name, args } = call else {
                    continue;
                };
                if !is_resolvable(name, prog, local_names, other_module_names) {
                    // `Expr::FuncCall` in expression position (unlike
                    // `Stmt::CallSub`) reaches the real builtin dispatch at
                    // runtime, so its actual failure text depends on which
                    // dispatch arm the name matches — e.g. `wsf_textjoin`
                    // fails inside `eval_wsf` with "WorksheetFunction.
                    // textjoin is not implemented", not the generic
                    // "Unknown VBA function" text a name matching no arm at
                    // all gets. `vm::builtin_call_error` asks the VM
                    // itself, so this always matches word-for-word.
                    let msg = vm::builtin_call_error(name)
                        .unwrap_or_else(|| format!("Unknown VBA function: '{}'", name));
                    return Some((msg, s.span));
                }
                if let Some(bounds) = resolved_user_proc_arg_bounds(name, prog, local_names)
                    && !argument_count_matches(args.len(), bounds)
                {
                    return Some((
                        format!(
                            "'{}' expects {} argument(s), got {}",
                            name,
                            format_arg_bounds(bounds),
                            args.len()
                        ),
                        s.span,
                    ));
                }
            }
        }

        for nested in nested_bodies(&s.stmt) {
            if let Some(v) =
                check_body_for_compile_errors(nested, prog, local_names, other_module_names, labels)
            {
                return Some(v);
            }
        }
    }
    None
}

/// `run_check`'s own way of surfacing the argument-count and GoTo-label
/// checks `compile_check_errors` also runs (see that function's doc for the
/// exact rules) — without this, `elixcee check` could report a program
/// clean that `Vm::run_sub`'s pre-flight pass would then refuse to run a
/// single statement of, since neither check was previously known to this
/// command at all. A parallel walk rather than a shared one with
/// `check_body_for_compile_errors`: that function stops at the first
/// violation (right for a pre-flight gate); this one collects every
/// violation as a located `Diagnostic` (right for a report meant to be read
/// in full). Deliberately does NOT re-check undefined-name resolution —
/// `walk_body`/`walk_expr` already report that as E1002, and running it
/// again here would double-report the same finding under two codes; that's
/// also why, unlike `compile_check_errors`, this never needs
/// `other_module_names` — the only thing that parameter is for.
fn collect_extra_compile_diagnostics(
    prog: &Program,
    source: &str,
    file: &str,
    diags: &mut Vec<Diagnostic>,
) {
    for sub in &prog.subs {
        let local_names = class_scope_names(prog, &sub.name, &sub.params, &sub.body);
        let mut labels = HashSet::new();
        collect_labels(&sub.body, &mut labels);
        collect_extra_compile_diagnostics_body(
            &sub.body,
            prog,
            &local_names,
            &labels,
            source,
            file,
            diags,
        );
    }
    for func in &prog.funcs {
        let local_names = class_scope_names(prog, &func.name, &func.params, &func.body);
        let mut labels = HashSet::new();
        collect_labels(&func.body, &mut labels);
        collect_extra_compile_diagnostics_body(
            &func.body,
            prog,
            &local_names,
            &labels,
            source,
            file,
            diags,
        );
    }
    for property in &prog.properties {
        let local_names = class_scope_names(prog, &property.name, &property.params, &property.body);
        let mut labels = HashSet::new();
        collect_labels(&property.body, &mut labels);
        collect_extra_compile_diagnostics_body(
            &property.body,
            prog,
            &local_names,
            &labels,
            source,
            file,
            diags,
        );
    }
}

fn collect_extra_compile_diagnostics_body(
    body: &[SpannedStmt],
    prog: &Program,
    local_names: &HashSet<String>,
    labels: &HashSet<String>,
    source: &str,
    file: &str,
    diags: &mut Vec<Diagnostic>,
) {
    for s in body {
        match &s.stmt {
            Stmt::GoTo(label)
            | Stmt::Resume {
                label: Some(label), ..
            } if !labels.contains(label) => {
                diags.push(Diagnostic {
                    severity: "error",
                    code: "E1009",
                    kind: "undefined_label",
                    message: format!(
                        "{}: label '{label}' not found",
                        if matches!(s.stmt, Stmt::Resume { .. }) {
                            "Resume"
                        } else {
                            "GoTo"
                        }
                    ),
                    location: Some(locate(source, file, s.span)),
                });
            }
            Stmt::OnErrorGoTo(label) if !labels.contains(label) => {
                diags.push(Diagnostic {
                    severity: "error",
                    code: "E1009",
                    kind: "undefined_label",
                    message: format!("On Error GoTo: label '{}' not found", label),
                    location: Some(locate(source, file, s.span)),
                });
            }
            Stmt::CallSub { name, args } | Stmt::BareCall { name, args } => {
                if let Some(bounds) = resolved_user_proc_arg_bounds(name, prog, local_names)
                    && !argument_count_matches(args.len(), bounds)
                {
                    diags.push(Diagnostic {
                        severity: "error",
                        code: "E1008",
                        kind: "argument_count_mismatch",
                        message: format!(
                            "'{}' expects {} argument(s), got {}",
                            name,
                            format_arg_bounds(bounds),
                            args.len()
                        ),
                        location: Some(locate(source, file, s.span)),
                    });
                }
            }
            _ => {}
        }

        let mut exprs = Vec::new();
        collect_stmt_exprs(&s.stmt, &mut exprs);
        exprs.extend(&s.range_addrs);
        for e in exprs {
            let mut calls = Vec::new();
            collect_func_calls(e, &mut calls);
            for call in calls {
                let Expr::FuncCall { name, args } = call else {
                    continue;
                };
                if let Some(bounds) = resolved_user_proc_arg_bounds(name, prog, local_names)
                    && !argument_count_matches(args.len(), bounds)
                {
                    diags.push(Diagnostic {
                        severity: "error",
                        code: "E1008",
                        kind: "argument_count_mismatch",
                        message: format!(
                            "'{}' expects {} argument(s), got {}",
                            name,
                            format_arg_bounds(bounds),
                            args.len()
                        ),
                        location: Some(locate(source, file, s.span)),
                    });
                }
            }
        }

        for nested in nested_bodies(&s.stmt) {
            collect_extra_compile_diagnostics_body(
                nested,
                prog,
                local_names,
                labels,
                source,
                file,
                diags,
            );
        }
    }
}

/// Recursively walk a statement list looking for interactive calls and
/// undefined Sub/Function calls. If you add a new `Stmt` variant with a
/// nested `Vec<SpannedStmt>` body, add a matching arm to the inner `match`
/// below too — its wildcard arm silently skips anything not listed there.
#[allow(clippy::too_many_arguments)]
fn walk_body(
    body: &[SpannedStmt],
    prog: &Program,
    local_names: &HashSet<String>,
    other_module_names: &HashSet<String>,
    source: &str,
    file: &str,
    diags: &mut Vec<Diagnostic>,
) {
    for s in body {
        if let Stmt::MsgBox { .. } = &s.stmt {
            diags.push(Diagnostic {
                severity: "info",
                code: "I1001",
                kind: "interactive_call",
                message: "MsgBox displays a dialog and blocks headless execution".to_string(),
                location: Some(locate(source, file, s.span)),
            });
        }

        let bare_reason = match &s.stmt {
            Stmt::BareCall { name, .. }
                if name != "randomize" && !is_user_procedure(name, prog, other_module_names) =>
            {
                Some(parser::bare_statement_reason(name))
            }
            _ => None,
        };
        // A method call on an object `check` cannot type is reported only
        // when it is a blocked external effect (`ThisWorkbook.Save`); a
        // class-module method call must stay silent.
        let method_reason = match &s.stmt {
            Stmt::ObjectMethodCall { target, method, .. } => {
                let builtin_target = matches!(
                    target,
                    ObjectTarget::Variable(name)
                        if matches!(
                            name.as_str(),
                            "thisworkbook" | "activeworkbook" | "activesheet" | "application"
                        )
                );
                Some(vm::object_method_noop_reason(target, method)).filter(|reason| {
                    builtin_target || unsupported_diagnostic_kind(reason).0 == "error"
                })
            }
            _ => None,
        };
        let unsupported_reason = match &s.stmt {
            Stmt::Unsupported { reason } => Some(reason),
            _ => bare_reason.as_ref().or(method_reason.as_ref()),
        };
        if let Some(reason) = unsupported_reason {
            let (severity, code, kind) = unsupported_diagnostic_kind(reason);
            diags.push(Diagnostic {
                severity,
                code,
                kind,
                message: reason.clone(),
                location: Some(locate(source, file, s.span)),
            });
        }

        if let Stmt::CallSub { name, .. } = &s.stmt
            && !is_resolvable(name, prog, local_names, other_module_names)
        {
            diags.push(Diagnostic {
                severity: "error",
                code: "E1002",
                kind: "undefined_sub_or_function",
                message: format!("Sub/Function '{}' not found", name),
                location: Some(locate(source, file, s.span)),
            });
        }

        // Walk every expression reachable from this statement (assignment
        // values, cell indices, condition expressions, etc.) — not just
        // nested statement bodies — looking for undefined FuncCall targets
        // buried anywhere inside them.
        let mut exprs = Vec::new();
        collect_stmt_exprs(&s.stmt, &mut exprs);
        exprs.extend(&s.range_addrs);
        for e in exprs {
            walk_expr(
                e,
                prog,
                local_names,
                other_module_names,
                s.span,
                source,
                file,
                diags,
            );
        }

        match &s.stmt {
            Stmt::WithSheet { body, .. }
            | Stmt::For { body, .. }
            | Stmt::ForEach { body, .. }
            | Stmt::DoLoop { body, .. }
            | Stmt::With { body, .. } => walk_body(
                body,
                prog,
                local_names,
                other_module_names,
                source,
                file,
                diags,
            ),
            Stmt::If {
                then_body,
                else_body,
                ..
            } => {
                walk_body(
                    then_body,
                    prog,
                    local_names,
                    other_module_names,
                    source,
                    file,
                    diags,
                );
                walk_body(
                    else_body,
                    prog,
                    local_names,
                    other_module_names,
                    source,
                    file,
                    diags,
                );
            }
            Stmt::SelectCase {
                cases, else_body, ..
            } => {
                for (_, case_body) in cases {
                    walk_body(
                        case_body,
                        prog,
                        local_names,
                        other_module_names,
                        source,
                        file,
                        diags,
                    );
                }
                walk_body(
                    else_body,
                    prog,
                    local_names,
                    other_module_names,
                    source,
                    file,
                    diags,
                );
            }
            _ => {}
        }
    }
}

/// Push every `Expr` directly reachable from `stmt` (assignment values, cell
/// indices, condition expressions, `Select Case` match arms, etc.) into
/// `out` — nested statement bodies are walked separately by `walk_body`, not
/// here. Written as an exhaustive match (no wildcard arm) so adding a new
/// `Stmt` variant forces a decision about what expressions it carries,
/// instead of silently under-checking it.
fn collect_stmt_exprs<'a>(stmt: &'a Stmt, out: &mut Vec<&'a Expr>) {
    match stmt {
        Stmt::Assignment { value, .. } => out.push(value),
        Stmt::StaticDecl { declaration } => collect_stmt_exprs(declaration, out),
        Stmt::CellWrite { row, col, value } => {
            out.push(row);
            out.push(col);
            out.push(value);
        }
        Stmt::SetCalcMode(_) => {}
        Stmt::SetAppProp { value, .. } => out.push(value),
        Stmt::RangeWrite { value, .. } => out.push(value),
        Stmt::RangeCopy { .. } => {}
        Stmt::RangeObjectCopy { .. } => {}
        Stmt::ObjectPropertySet { object, value, .. } => {
            collect_object_exprs(object, out);
            out.push(value);
        }
        Stmt::ObjectMethod { object, args, .. }
        | Stmt::WorkbookMethod {
            workbook: object,
            args,
            ..
        } => {
            collect_object_exprs(object, out);
            out.extend(args);
        }
        Stmt::CollectionAdd {
            item,
            key,
            before,
            after,
            ..
        } => {
            out.push(item);
            if let Some(e) = key {
                out.push(e);
            }
            if let Some(e) = before {
                out.push(e);
            }
            if let Some(e) = after {
                out.push(e);
            }
        }
        Stmt::CollectionRemove { index, .. } => out.push(index),
        Stmt::Set { value, .. } => collect_object_exprs(value, out),
        Stmt::SetObjectMember { args, value, .. } => {
            out.extend(args);
            collect_object_exprs(value, out);
        }
        Stmt::ObjectPropertyLet { args, value, .. } => {
            out.extend(args);
            out.push(value);
        }
        Stmt::SetObjectArray { indices, value, .. } => {
            out.extend(indices);
            collect_object_exprs(value, out);
        }
        Stmt::RangePaste { args, .. } => out.extend(args),
        Stmt::SheetRangePaste { sheet, .. } => out.push(sheet),
        Stmt::SheetProtection { sheet, ui_only, .. } => {
            out.push(sheet);
            if let Some(e) = ui_only {
                out.push(e);
            }
        }
        Stmt::RangeClear { .. } => {}
        Stmt::RangeOffsetWrite {
            row_off,
            col_off,
            value,
            ..
        } => {
            out.push(row_off);
            out.push(col_off);
            out.push(value);
        }
        Stmt::RangeDelete { .. } => {}
        Stmt::RangeInsert { .. } => {}
        Stmt::RowColDelete { index, .. } => out.push(index),
        Stmt::RowColInsert { index, .. } => out.push(index),
        Stmt::SheetRowColEdit { sheet, index, .. } => {
            out.push(sheet);
            out.push(index);
        }
        Stmt::RangeSort { .. } => {}
        Stmt::RangeAutoFilter { args, .. } => out.extend(args),
        Stmt::RangeName { .. } => {}
        Stmt::SheetCellWrite {
            sheet,
            row,
            col,
            value,
        } => {
            out.push(sheet);
            out.push(row);
            out.push(col);
            out.push(value);
        }
        Stmt::SheetRangeWrite { sheet, value, .. } => {
            out.push(sheet);
            out.push(value);
        }
        Stmt::SheetPropertySet { sheet, value, .. } => {
            out.push(sheet);
            out.push(value);
        }
        Stmt::SheetActivate { sheet } => out.push(sheet),
        Stmt::WithSheet { .. } => {}
        Stmt::SheetsAdd => {}
        Stmt::SheetsDelete { sheet } => out.push(sheet),
        Stmt::For { from, to, step, .. } => {
            out.push(from);
            out.push(to);
            if let Some(s) = step {
                out.push(s);
            }
        }
        Stmt::ForEach { .. } => {}
        Stmt::If { condition, .. } => out.push(condition),
        Stmt::DoLoop {
            pre_cond,
            post_cond,
            ..
        } => {
            if let Some((_, e)) = pre_cond {
                out.push(e);
            }
            if let Some((_, e)) = post_cond {
                out.push(e);
            }
        }
        Stmt::SelectCase { expr, cases, .. } => {
            out.push(expr);
            for (matches, _) in cases {
                for m in matches {
                    match m {
                        CaseMatch::Value(e) => out.push(e),
                        CaseMatch::Range(a, b) => {
                            out.push(a);
                            out.push(b);
                        }
                        CaseMatch::IsOp(_, e) => out.push(e),
                    }
                }
            }
        }
        Stmt::ExitFor | Stmt::ExitDo | Stmt::ExitSub | Stmt::ExitFunction => {}
        Stmt::OnError { .. } => {}
        Stmt::OnErrorGoTo(_) => {}
        Stmt::Label(_) => {}
        Stmt::GoTo(_) => {}
        Stmt::Resume { .. } => {}
        Stmt::CallSub { args, .. } | Stmt::BareCall { args, .. } => {
            for a in args {
                out.push(a);
            }
        }
        Stmt::ObjectMethodCall { args, .. } => {
            for arg in args {
                out.push(arg);
            }
        }
        Stmt::Dim => {}
        Stmt::DimBare { .. } => {}
        Stmt::DimArray { sizes, .. } => {
            for d in sizes {
                out.push(&d.upper);
                if let Some(lo) = &d.lower {
                    out.push(lo);
                }
            }
        }
        Stmt::ReDim { sizes, .. } => {
            for d in sizes {
                out.push(&d.upper);
                if let Some(lo) = &d.lower {
                    out.push(lo);
                }
            }
        }
        Stmt::Erase { .. } => {}
        Stmt::ArrayWrite { indices, value, .. } => {
            for i in indices {
                out.push(i);
            }
            out.push(value);
        }
        Stmt::With { target, .. } => {
            // A `With Cells(r, c)` target's index expressions are real
            // expressions and must be walked like any other.
            if let WithTarget::Cells(row, col) = target {
                out.push(row);
                out.push(col);
            } else if let WithTarget::Object(object) = target {
                collect_object_exprs(object, out);
            }
        }
        Stmt::WithDot { member, value } => {
            if let WithMember::Cells { row, col, .. } = member {
                out.push(row);
                out.push(col);
            }
            out.push(value);
        }
        Stmt::MsgBox { message } => out.push(message),
        Stmt::DebugPrint { values } => out.extend(values),
        Stmt::DebugAssert { condition } => out.push(condition),
        Stmt::RecordSet { value, .. } => out.push(value),
        Stmt::DimRecord { .. } => {}
        Stmt::DimObjectNew { value, .. } => collect_object_exprs(value, out),
        Stmt::DimArrayRecord { sizes, .. } => {
            for s in sizes {
                if let Some(lower) = &s.lower {
                    out.push(lower);
                }
                out.push(&s.upper);
            }
        }
        Stmt::DimMulti(decls) => {
            for d in decls {
                collect_stmt_exprs(d, out);
            }
        }
        Stmt::RecordSetNested { value, .. } => out.push(value),
        Stmt::ArrayRecordSet { indices, value, .. } => {
            for i in indices {
                out.push(i);
            }
            out.push(value);
        }
        Stmt::RecordPathSet { path, value, .. } => {
            out.extend(path_indices(path));
            out.push(value);
        }
        Stmt::ArrayElementType { .. } => {}
        Stmt::Unsupported { .. } => {}
        Stmt::ErrClear => {}
        Stmt::ErrRaise {
            number,
            source,
            description,
            help_file,
            help_context,
        } => {
            out.push(number);
            if let Some(e) = source {
                out.push(e);
            }
            if let Some(e) = description {
                out.push(e);
            }
            if let Some(e) = help_file {
                out.push(e);
            }
            if let Some(e) = help_context {
                out.push(e);
            }
        }
        Stmt::RaiseEvent { args, .. } => out.extend(args),
        Stmt::HostPropertySet {
            object,
            args,
            value,
            ..
        } => {
            collect_object_exprs(object, out);
            out.extend(args);
            out.push(value);
        }
        _ => debug_assert!(false, "unhandled {stmt:?}"),
    }
}

fn collect_object_exprs<'a>(object: &'a ObjectExpr, out: &mut Vec<&'a Expr>) {
    match object {
        ObjectExpr::NewCollection
        | ObjectExpr::NewDictionary
        | ObjectExpr::NewClass(_)
        | ObjectExpr::RangeLit(_)
        | ObjectExpr::Var(_) => {}
        ObjectExpr::Member { .. } => {}
        ObjectExpr::MethodCall { args, .. }
        | ObjectExpr::SheetsAdd(args)
        | ObjectExpr::WorkbooksOpen(args) => out.extend(args),
        ObjectExpr::WorkbooksItem(item) => out.push(item),
        ObjectExpr::CollectionItem { index, .. } => out.push(index),
        ObjectExpr::ObjectArrayItem { indices, .. } => out.extend(indices),
        ObjectExpr::Area(base, index) => {
            collect_object_exprs(base, out);
            out.push(index);
        }
        ObjectExpr::Union(parts) | ObjectExpr::Intersect(parts) => {
            for part in parts {
                collect_object_exprs(part, out);
            }
        }
        ObjectExpr::Nav { base, args, .. } => {
            collect_object_exprs(base, out);
            out.extend(args);
        }
        ObjectExpr::SpecialCells {
            base,
            cell_type,
            value,
        } => {
            collect_object_exprs(base, out);
            out.push(cell_type);
            if let Some(value) = value {
                out.push(value);
            }
        }
        ObjectExpr::Find {
            base,
            what,
            after,
            options,
        } => {
            collect_object_exprs(base, out);
            out.push(what);
            if let Some(after) = after {
                collect_object_exprs(after, out);
            }
            out.extend(
                [
                    &options.look_in,
                    &options.look_at,
                    &options.search_order,
                    &options.search_direction,
                    &options.match_case,
                ]
                .into_iter()
                .flatten()
                .map(|expr| expr.as_ref()),
            );
        }
        ObjectExpr::FindNext { base, after, .. } => {
            collect_object_exprs(base, out);
            if let Some(after) = after {
                collect_object_exprs(after, out);
            }
        }
    }
}

/// Recursively walk an expression looking for calls to undefined
/// Sub/Function names, attributing any finding to `stmt_span` — expressions
/// don't carry their own span (Milestone A.5's statement-level granularity
/// decision: `location` points at the enclosing statement, not the exact
/// sub-expression, same as runtime error locations do).
#[allow(clippy::too_many_arguments)]
fn walk_expr(
    expr: &Expr,
    prog: &Program,
    local_names: &HashSet<String>,
    other_module_names: &HashSet<String>,
    stmt_span: SourceSpan,
    source: &str,
    file: &str,
    diags: &mut Vec<Diagnostic>,
) {
    match expr {
        Expr::WithRangeAddrs { addrs, expr } => {
            for part in addrs.iter().chain(std::iter::once(expr.as_ref())) {
                walk_expr(
                    part,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::FuncCall { name, args } => {
            let user_defined = prog.funcs.iter().any(|f| f.name == *name)
                || other_module_names.contains(name.as_str());
            if !user_defined && matches!(name.as_str(), "inputbox" | "app_inputbox") {
                diags.push(Diagnostic {
                    severity: "info",
                    code: "I1001",
                    kind: "interactive_call",
                    message: "InputBox asks the user; headless runs return its Default (or \"\" / False) unless the host answers (--input)".to_string(),
                    location: Some(locate(source, file, stmt_span)),
                });
            }
            if name == "__application_ontime" {
                diags.push(Diagnostic {
                    severity: "info",
                    code: "I1004",
                    kind: "scheduled_call",
                    message: "Application.OnTime: the procedure runs after the macro finishes, without waiting for the time".to_string(),
                    location: Some(locate(source, file, stmt_span)),
                });
            }
            if !user_defined && name == "dir" {
                diags.push(dir_diagnostic(source, file, stmt_span));
            }
            if !is_resolvable(name, prog, local_names, other_module_names) {
                diags.push(Diagnostic {
                    severity: "error",
                    code: "E1002",
                    kind: "undefined_sub_or_function",
                    message: format!("Unknown VBA function: '{}'", name),
                    location: Some(locate(source, file, stmt_span)),
                });
            }
            for a in args {
                walk_expr(
                    a,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::BinOp { lhs, rhs, .. } => {
            walk_expr(
                lhs,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                rhs,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::UnaryMinus(e) | Expr::UnaryNot(e) => walk_expr(
            e,
            prog,
            local_names,
            other_module_names,
            stmt_span,
            source,
            file,
            diags,
        ),
        Expr::CellRead { row, col } => {
            walk_expr(
                row,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                col,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::RangeOffsetRead {
            row_off, col_off, ..
        } => {
            walk_expr(
                row_off,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                col_off,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::CellsFind {
            what, match_case, ..
        } => {
            walk_expr(
                what,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            if let Some(match_case) = match_case {
                walk_expr(
                    match_case,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::SheetCellRead { sheet, row, col } => {
            walk_expr(
                sheet,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                row,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                col,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::SheetRangeRead { sheet, .. } => {
            walk_expr(
                sheet,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::WorkbookQualifiedSheet { workbook, sheet } => {
            walk_expr(
                workbook,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                sheet,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::CellsEndProp { row, col, .. } => {
            walk_expr(
                row,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
            walk_expr(
                col,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::ArrayRecordGet { indices, .. } => {
            for i in indices {
                walk_expr(
                    i,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::ElementAt { base, indices } => {
            for i in std::iter::once(base.as_ref()).chain(indices) {
                walk_expr(
                    i,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::RecordPathGet { path, .. } => {
            for i in path_indices(path) {
                walk_expr(
                    i,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::CollectionItem { index, .. } => walk_expr(
            index,
            prog,
            local_names,
            other_module_names,
            stmt_span,
            source,
            file,
            diags,
        ),
        Expr::ObjectRead { object, args, .. } => {
            let mut parts = Vec::new();
            collect_object_exprs(object, &mut parts);
            parts.extend(args);
            for arg in parts {
                walk_expr(
                    arg,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::ObjectMethodCall { args, .. } => {
            for arg in args {
                walk_expr(
                    arg,
                    prog,
                    local_names,
                    other_module_names,
                    stmt_span,
                    source,
                    file,
                    diags,
                );
            }
        }
        Expr::NamedArg { value, .. } => {
            walk_expr(
                value,
                prog,
                local_names,
                other_module_names,
                stmt_span,
                source,
                file,
                diags,
            );
        }
        Expr::Var(name) if name == "dir" && !local_names.contains(name.as_str()) => {
            diags.push(dir_diagnostic(source, file, stmt_span));
        }
        Expr::Integer(_)
        | Expr::Float(_)
        | Expr::Str(_)
        | Expr::Bool(_)
        | Expr::Var(_)
        | Expr::OmittedArg
        | Expr::RangeRead { .. }
        | Expr::RowsCount
        | Expr::ColsCount
        | Expr::ActiveSheetRef
        | Expr::ObjectVarSheet(_)
        | Expr::RecordGet { .. }
        | Expr::RecordGetNested { .. }
        // `<var> Is Nothing` holds only a variable name, and a bare
        // `.member` read holds only field names — no sub-expression and no
        // callable in either, so nothing for the undefined-Sub/Function walk.
        | Expr::IsNothing(_)
        | Expr::WithDot(_)
        | Expr::ErrNumber
        | Expr::ErrDescription
        | Expr::ErrSource
        | Expr::ErrHelpFile
        | Expr::ErrHelpContext => {}
        _ => debug_assert!(false, "unhandled {expr:?}"),
    }
}

/// `true` iff no diagnostic has `severity == "error"`.
pub fn all_ok(diags: &[Diagnostic]) -> bool {
    !diags.iter().any(|d| d.severity == "error")
}

/// `{"schema_version":1,"ok":...,"diagnostics":[...]}` — the `check`
/// subcommand's own JSON shape (distinct from the run-mode success/error
/// shape in `src/diagnostics.rs`, since `check` reports a batch of findings
/// rather than one result).
pub fn diagnostics_to_json(diags: &[Diagnostic]) -> String {
    let items: Vec<String> = diags.iter().map(diagnostic_to_json).collect();
    format!(
        "{{\"schema_version\":1,\"ok\":{},\"diagnostics\":[{}]}}",
        all_ok(diags),
        items.join(","),
    )
}

fn diagnostic_to_json(d: &Diagnostic) -> String {
    let location_json = match &d.location {
        Some(loc) => format!(
            "{{\"file\":{},\"line\":{},\"column\":{}}}",
            json_string(&loc.file),
            loc.line,
            loc.column,
        ),
        None => "null".to_string(),
    };
    format!(
        "{{\"severity\":{},\"code\":{},\"kind\":{},\"message\":{},\"location\":{}}}",
        json_string(d.severity),
        json_string(d.code),
        json_string(d.kind),
        json_string(&d.message),
        location_json,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    fn codes(diags: &[Diagnostic]) -> Vec<&str> {
        diags.iter().map(|d| d.code).collect()
    }

    #[test]
    fn clean_program_has_no_diagnostics() {
        let diags = run_check(
            "Sub Main()\n    Cells(1, 1).Value = 1\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
        assert!(all_ok(&diags));
    }

    #[test]
    fn parse_error_short_circuits_everything_else() {
        let diags = run_check("Sub Main(\n    x = 1\n", "f.bas", Some("Main"));
        assert_eq!(codes(&diags), vec!["E2001"]);
        assert_eq!(diags[0].severity, "error");
        assert!(diags[0].location.is_some());
        assert!(!all_ok(&diags));
    }

    #[test]
    fn missing_entrypoint_is_reported() {
        let diags = run_check(
            "Sub Main()\n    x = 1\nEnd Sub\n",
            "f.bas",
            Some("DoesNotExist"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
        assert_eq!(diags[0].kind, "undefined_sub_or_function");
        assert!(diags[0].location.is_none());
    }

    #[test]
    fn entrypoint_check_is_case_insensitive() {
        let diags = run_check("Sub Main()\n    x = 1\nEnd Sub\n", "f.bas", Some("MAIN"));
        assert!(diags.is_empty());
    }

    #[test]
    fn strict_compile_check_rejects_undeclared_option_explicit_reads() {
        let prog = parser::parse("Option Explicit\nSub Main()\n    Dim total As Long\n    total = missing + 1\nEnd Sub\n").unwrap();
        let (message, span) = compile_check_errors_strict(&prog, &HashSet::new()).unwrap();
        assert_eq!(
            message,
            "Variable 'missing' used without declaration under Option Explicit"
        );
        assert!(span.end > span.start);
    }

    #[test]
    fn strict_compile_check_finds_undeclared_names_in_every_expression_shape() {
        for (stmt, name) in [
            ("x = Cells(missing, 1).Value", "missing"),
            ("x = Cells(1, missing).Value", "missing"),
            ("x = Len(missing)", "missing"),
            ("x = -missing", "missing"),
            ("x = Not missing", "missing"),
            ("x = missing & \"a\"", "missing"),
            ("x = Range(\"A1\").Offset(missing, 0).Value", "missing"),
            ("x = Range(\"A1\").Offset(0, missing).Value", "missing"),
            ("x = Worksheets(missing).Range(\"A1\").Value", "missing"),
            (
                "x = Workbooks(missing).Worksheets(1).Range(\"A1\").Value",
                "missing",
            ),
            (
                "x = Workbooks(1).Worksheets(missing).Range(\"A1\").Value",
                "missing",
            ),
            ("x = coll(missing)", "missing"),
            ("x = c(missing)", "missing"),
            ("x = c.Item(missing)", "missing"),
            ("x = obj.Count", "obj"),
            ("x = c.Exists(missing)", "missing"),
            ("x = Cells.Find(missing).Row", "missing"),
            ("x = Range(\"A1\").Resize(missing).Count", "missing"),
            ("x = IIf(missing, 1, 2)", "missing"),
        ] {
            let source = format!(
                "Option Explicit\nSub Main()\n    Dim x, c As New Collection\n    {stmt}\nEnd Sub\n"
            );
            let Ok(prog) = parser::parse(&source) else {
                panic!("{stmt} does not parse");
            };
            let found = compile_check_errors_strict(&prog, &HashSet::new()).map(|(m, _)| m);
            assert_eq!(
                found.as_deref(),
                Some(
                    format!("Variable '{name}' used without declaration under Option Explicit")
                        .as_str()
                ),
                "{stmt}"
            );
        }
    }

    #[test]
    fn strict_compile_check_allows_explicit_dim_reads() {
        let prog = parser::parse(
            "Option Explicit\nSub Main()\n    Dim total As Long\n    total = 1\nEnd Sub\n",
        )
        .unwrap();
        assert!(compile_check_errors_strict(&prog, &HashSet::new()).is_none());
    }

    #[test]
    fn strict_compile_check_rejects_undeclared_assignment_targets() {
        let prog = parser::parse("Option Explicit\nSub Main()\n    total = 1\nEnd Sub\n").unwrap();
        let (message, _) = compile_check_errors_strict(&prog, &HashSet::new()).unwrap();
        assert_eq!(
            message,
            "Variable 'total' used without declaration under Option Explicit"
        );
    }

    #[test]
    fn no_macro_name_skips_entrypoint_check() {
        let diags = run_check("Sub Main()\n    x = 1\nEnd Sub\n", "f.bas", None);
        assert!(diags.is_empty());
    }

    #[test]
    fn input_box_and_dir_are_reported_as_info() {
        let diags = run_check(
            "Sub Main()\n    x = InputBox(\"a\")\n    y = Application.InputBox(\"b\", Type:=1)\n    f = Dir(\"*.csv\")\n    f = Dir\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1001", "I1001", "I1003", "I1003"]);
        assert!(all_ok(&diags));
    }

    #[test]
    fn top_level_msgbox_is_detected() {
        let diags = run_check(
            "Sub Main()\n    MsgBox \"hi\"\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1001"]);
        assert_eq!(diags[0].severity, "info");
        assert_eq!(diags[0].location.as_ref().unwrap().line, 2);
        assert!(all_ok(&diags)); // info-only, still "ok"
    }

    #[test]
    fn msgbox_nested_inside_if_and_for_is_detected() {
        let diags = run_check(
            "Sub Main()\n\
             \x20   For i = 1 To 3\n\
             \x20       If i = 2 Then\n\
             \x20           MsgBox \"two\"\n\
             \x20       End If\n\
             \x20   Next i\n\
             End Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1001"]);
    }

    #[test]
    fn multiple_msgbox_calls_are_all_reported_in_order() {
        let diags = run_check(
            "Sub Main()\n    MsgBox \"one\"\n    MsgBox \"two\"\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1001", "I1001"]);
        assert_eq!(diags[0].location.as_ref().unwrap().line, 2);
        assert_eq!(diags[1].location.as_ref().unwrap().line, 3);
    }

    #[test]
    fn json_shape_round_trips_severity_and_ok() {
        let diags = run_check(
            "Sub Main()\n    MsgBox \"hi\"\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        let json = diagnostics_to_json(&diags);
        assert!(json.contains("\"ok\":true"));
        assert!(json.contains("\"severity\":\"info\""));
        assert!(json.contains("\"code\":\"I1001\""));
    }

    #[test]
    fn json_shape_reports_ok_false_when_an_error_is_present() {
        let diags = run_check("Sub Main()\n    x = 1\nEnd Sub\n", "f.bas", Some("Nope"));
        let json = diagnostics_to_json(&diags);
        assert!(json.contains("\"ok\":false"));
    }

    // ── undefined Sub/Function call detection (B1.1) ────────────────────────

    #[test]
    fn undefined_callsub_target_is_reported() {
        let diags = run_check(
            "Sub Main()\n    Call Bogus(1)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
        assert_eq!(diags[0].message, "Sub/Function 'bogus' not found");
        assert_eq!(diags[0].location.as_ref().unwrap().line, 2);
    }

    #[test]
    fn undefined_bare_call_target_is_reported() {
        // `Bogus()` without the `Call` keyword goes through a different
        // CallSub construction site (parse_ident_stmt) than `Call Bogus(1)`
        // (parse_call_stmt) — this parser doesn't support the paren-less
        // `Bogus 1` space-separated-args form (it parses as a no-op), so
        // the parenthesized bare form is what actually exercises that path.
        let diags = run_check("Sub Main()\n    Bogus()\nEnd Sub\n", "f.bas", Some("Main"));
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn undefined_funccall_target_at_top_level_is_reported() {
        let diags = run_check(
            "Sub Main()\n    x = Bogus(1)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
        assert_eq!(diags[0].message, "Unknown VBA function: 'bogus'");
    }

    #[test]
    fn undefined_call_nested_inside_an_expression_uses_the_statement_location() {
        let diags = run_check(
            "Sub Main()\n    x = 1 + Bogus(2)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
        // No expression-level spans (Milestone A.5 decision) — location is
        // the enclosing statement's line, same as runtime error locations.
        assert_eq!(diags[0].location.as_ref().unwrap().line, 2);
    }

    #[test]
    fn undefined_call_nested_inside_a_cells_index_is_reported() {
        let diags = run_check(
            "Sub Main()\n    Cells(Bogus(1), 2).Value = 1\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn undefined_call_inside_a_collection_object_item_index_is_reported() {
        let diags = run_check(
            "Sub Main()\n    Set items = New Collection\n    Set x = items.Item(Bogus(1))\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn undefined_call_inside_a_collection_direct_with_target_is_reported() {
        let diags = run_check(
            "Sub Main()\n    Set items = New Collection\n    With items.Item(Bogus(1))\n    End With\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn undefined_call_inside_select_case_condition_is_reported() {
        let diags = run_check(
            "Sub Main()\n\
             \x20   Select Case Bogus(1)\n\
             \x20       Case 1\n\
             \x20   End Select\n\
             End Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn calling_a_real_user_sub_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    Call Helper(1)\nEnd Sub\n\
             Sub Helper(x)\n    y = x\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn calling_a_real_user_function_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    x = Helper(1)\nEnd Sub\n\
             Function Helper(n)\n    Helper = n\nEnd Function\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn builtin_vba_function_call_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    x = Len(\"hi\")\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn worksheet_function_call_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    x = WorksheetFunction.Sum(Range(\"A1:A2\"))\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn application_worksheet_function_call_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    x = Application.WorksheetFunction.Sum(Range(\"A1:A2\"))\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn user_function_shadowing_a_builtin_name_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    x = Len(1)\nEnd Sub\n\
             Function Len(n)\n    Len = n\nEnd Function\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    // ── array/variable reads must not be misread as undefined calls ────────
    // `arr(i)` and `func(i)` are syntactically identical in this AST (both
    // `Expr::FuncCall` — there's no separate array-index expression), so an
    // indexed read of a local variable is exactly the false-positive shape
    // this feature must never produce.

    #[test]
    fn indexing_a_split_result_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    parts = Split(\"a,b,c\", \",\")\n    x = parts(0)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty(), "{:?}", diags[0].message);
    }

    #[test]
    fn indexing_a_dim_array_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    Dim arr(10)\n    arr(0) = 1\n    x = arr(0)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty(), "{:?}", diags[0].message);
    }

    #[test]
    fn indexing_a_function_parameter_array_is_not_flagged() {
        let diags = run_check(
            "Sub Main()\n    x = Helper(1)\nEnd Sub\n\
             Function Helper(arr)\n    Helper = arr(0)\nEnd Function\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty(), "{:?}", diags[0].message);
    }

    #[test]
    fn a_genuinely_undefined_call_is_still_reported_alongside_a_real_array() {
        // Guards against the fix becoming so permissive it stops detecting
        // real typos once a program also happens to use arrays.
        let diags = run_check(
            "Sub Main()\n    Dim arr(10)\n    arr(0) = 1\n    x = Bogus(arr(0))\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
        assert_eq!(diags[0].message, "Unknown VBA function: 'bogus'");
    }

    // ── unsupported-construct detection (I1002) ─────────────────────────────

    #[test]
    fn bare_calls_to_user_procedures_are_checked_like_call_statements() {
        let ok = run_check(
            "Sub Fill(a, Optional b)\nEnd Sub\nSub Main()\n    Fill 1\n    Fill 1, 2\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(ok.is_empty(), "{:?}", codes(&ok));
        let wrong = run_check(
            "Sub Fill(a)\nEnd Sub\nSub Main()\n    Fill 1, 2\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&wrong), vec!["E1008"]);
        let unknown = run_check("Sub Main()\n    Beep\nEnd Sub\n", "f.bas", Some("Main"));
        assert_eq!(codes(&unknown), vec!["I1002"]);
        let blocked = run_check(
            "Sub Main()\n    ThisWorkbook.Save\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&blocked), vec!["I1002"]);
    }

    #[test]
    fn debug_print_is_not_an_unsupported_construct_diagnostic() {
        let diags = run_check(
            "Sub Main()\n    Debug.Print \"hi\"\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn create_object_is_an_explicitly_blocked_external_effect() {
        let diags = run_check(
            "Sub Main()\n    Set d = CreateObject(\"Scripting.FileSystemObject\")\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1010"]);
        assert_eq!(diags[0].severity, "error");
        assert_eq!(diags[0].kind, "blocked_external_effect");
        assert!(
            diags[0]
                .message
                .contains("CreateObject".to_lowercase().as_str())
        );
    }

    #[test]
    fn common_external_effect_forms_are_all_blocked() {
        for (construct, source) in [
            ("GetObject", "Set b = GetObject(\"book.xlsx\")"),
            ("Shell", "Shell \"echo unsafe\""),
            ("Open", "Open \"output.txt\" For Output As #1"),
            ("Kill", "Kill \"output.txt\""),
        ] {
            let diags = run_check(
                &format!("Sub Main()\n    {source}\nEnd Sub\n"),
                "f.bas",
                Some("Main"),
            );
            assert_eq!(codes(&diags), vec!["E1010"], "{construct}");
            assert_eq!(diags[0].severity, "error", "{construct}");
            assert_eq!(diags[0].kind, "blocked_external_effect", "{construct}");
        }
    }

    #[test]
    fn unrecognized_range_property_is_an_unsupported_construct_diagnostic() {
        let diags = run_check(
            "Sub Main()\n    Range(\"A1\").Comment.Visible = True\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1002"]);
        assert!(
            diags[0].message.contains("comment"),
            "{:?}",
            diags[0].message
        );
    }

    #[test]
    fn unrecognized_sheets_method_is_an_unsupported_construct_diagnostic() {
        let diags = run_check(
            "Sub Main()\n    Sheets.Foo\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1002"]);
        assert!(
            diags[0].message.contains("Sheets.foo"),
            "{:?}",
            diags[0].message
        );
    }

    #[test]
    fn bare_statement_call_is_an_unsupported_construct_diagnostic() {
        let diags = run_check("Sub Main()\n    Foo\nEnd Sub\n", "f.bas", Some("Main"));
        assert_eq!(codes(&diags), vec!["I1002"]);
        assert!(diags[0].message.contains("'foo'"), "{:?}", diags[0].message);
    }

    #[test]
    fn unsupported_construct_nested_inside_if_and_for_is_detected() {
        let diags = run_check(
            "Sub Main()\n\
             \x20   For i = 1 To 3\n\
             \x20       If i = 2 Then\n\
             \x20           Debug.Print \"two\"\n\
             \x20       End If\n\
             \x20   Next i\n\
             End Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn unsupported_construct_alone_is_still_ok() {
        // Info-only finding — the macro still runs to completion, this is
        // a heads-up, not a failure (mirrors the MsgBox info-only test).
        let diags = run_check(
            "Sub Main()\n    Debug.Print \"hi\"\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(all_ok(&diags));
    }

    #[test]
    fn unsupported_construct_coexists_with_a_real_error() {
        let diags = run_check(
            "Sub Main()\n    Debug.Print \"hi\"\n    x = Bogus(1)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
        assert!(!all_ok(&diags));
    }

    #[test]
    fn module_level_const_with_modifier_is_supported() {
        let diags = run_check(
            "Public Const MAX_RETRIES = 5\nSub Main()\n    a = 1\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(
            codes(&diags).is_empty(),
            "unexpected diagnostics: {}",
            codes(&diags).join(",")
        );
        assert!(all_ok(&diags));
    }

    #[test]
    fn module_level_unrecognized_line_is_an_unsupported_construct_diagnostic() {
        let diags = run_check(
            "Declare Function Foo Lib \"x.dll\" ()\nSub Main()\n    a = 1\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1002"]);
        assert!(
            diags[0].message.contains("declare"),
            "{:?}",
            diags[0].message
        );
    }

    #[test]
    fn module_level_plain_declaration_is_not_flagged() {
        // Group A parity: no separate module scope exists at runtime, so a
        // plain `Public x`/`Dim x` with no value is a harmless no-op, same
        // as the already-excluded Sub-level case — not a gap worth a
        // diagnostic.
        let diags = run_check(
            "Public x As Long\nSub Main()\n    x = 1\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn unsupported_construct_nested_inside_with_record_is_detected() {
        let diags = run_check(
            "Sub Main()\n    With p\n        .Field\n    End With\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["I1002"]);
        // The message names the member, not `p.field`: the With target is no
        // longer substituted into the body at parse time (it's resolved at
        // runtime), so the parser genuinely doesn't know the variable's name
        // here. The diagnostic still points at the same statement.
        assert!(
            diags[0].message.contains(".field"),
            "{:?}",
            diags[0].message
        );
    }

    // ── run_check_in_project (Milestone B2) ─────────────────────────────────

    #[test]
    fn cross_module_call_is_not_flagged_when_other_module_names_are_given() {
        let mut others = HashSet::new();
        others.insert("helper".to_string());
        let diags = run_check_in_project(
            "Sub Main()\n    Call Helper()\nEnd Sub\n",
            "module2.bas",
            Some("Main"),
            &others,
        );
        assert!(
            diags.is_empty(),
            "expected no diagnostics, got {} entries",
            diags.len()
        );
    }

    #[test]
    fn genuinely_undefined_call_is_still_flagged_in_project_mode() {
        let others = HashSet::new();
        let diags = run_check_in_project(
            "Sub Main()\n    Call Bogus()\nEnd Sub\n",
            "module2.bas",
            Some("Main"),
            &others,
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn run_check_without_project_context_still_flags_a_cross_module_name() {
        // Sanity check that run_check (the single-file wrapper) is
        // unaffected by the new project-aware path — a call this module
        // can't see is still (correctly, for a single-file check) flagged.
        let diags = run_check(
            "Sub Main()\n    Call Helper()\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    // ── compile_check_errors: Vm::run_sub's pre-flight compile-error pass ──

    fn parse_ok(src: &str) -> Program {
        parser::parse_with_span(src).unwrap_or_else(|e| panic!("should parse: {}", e.message))
    }

    fn compile_errors(src: &str) -> Option<(String, SourceSpan)> {
        compile_check_errors(&parse_ok(src), &HashSet::new())
    }

    #[test]
    fn clean_program_has_no_compile_errors() {
        assert!(compile_errors("Sub Main()\n    x = 1\nEnd Sub\n").is_none());
    }

    #[test]
    fn undefined_sub_call_is_a_compile_error() {
        let (msg, _) = compile_errors("Sub Main()\n    Call Helper()\nEnd Sub\n").unwrap();
        assert_eq!(msg, "Sub/Function 'helper' not found");
    }

    #[test]
    fn undefined_function_used_in_an_expression_is_a_compile_error() {
        let (msg, _) = compile_errors("Sub Main()\n    x = Helper(1)\nEnd Sub\n").unwrap();
        assert_eq!(msg, "Unknown VBA function: 'helper'");
    }

    #[test]
    fn undefined_call_nested_inside_another_call_is_still_caught() {
        // Foo is defined but Bar isn't — the outer call resolves, the
        // buried inner one doesn't; collect_func_calls must recurse into
        // Foo's own argument list to find it.
        let (msg, _) = compile_errors(
            "Function Foo(n)\n    Foo = n\nEnd Function\nSub Main()\n    x = Foo(Bar(1))\nEnd Sub\n",
        )
        .unwrap();
        assert_eq!(msg, "Unknown VBA function: 'bar'");
    }

    #[test]
    fn defined_sub_call_with_the_right_arg_count_is_not_a_compile_error() {
        assert!(compile_errors(
            "Sub Helper(a, b)\n    x = a + b\nEnd Sub\nSub Main()\n    Call Helper(1, 2)\nEnd Sub\n"
        )
        .is_none());
    }

    #[test]
    fn too_few_arguments_to_a_same_module_sub_is_a_compile_error() {
        let (msg, _) = compile_errors(
            "Sub Helper(a, b)\n    x = a + b\nEnd Sub\nSub Main()\n    Call Helper(1)\nEnd Sub\n",
        )
        .unwrap();
        assert_eq!(msg, "'helper' expects 2 argument(s), got 1");
    }

    #[test]
    fn too_many_arguments_to_a_same_module_function_is_a_compile_error() {
        let (msg, _) = compile_errors(
            "Function Helper(a)\n    Helper = a\nEnd Function\nSub Main()\n    x = Helper(1, 2)\nEnd Sub\n",
        )
        .unwrap();
        assert_eq!(msg, "'helper' expects 1 argument(s), got 2");
    }

    #[test]
    fn array_index_read_is_not_mistaken_for_an_argument_count_mismatch() {
        // `arr(1, 2)` and a 2-arg function call are syntactically identical
        // (`Expr::FuncCall`) — `arr` being a locally-Dim'd array must take
        // precedence, exactly as `is_resolvable` already establishes for
        // the undefined-name check.
        assert!(
            compile_errors(
                "Sub Main()\n    Dim arr(3, 3)\n    arr(1, 1) = 5\n    x = arr(1, 1)\nEnd Sub\n"
            )
            .is_none()
        );
    }

    #[test]
    fn goto_to_an_undefined_label_is_a_compile_error() {
        let (msg, _) = compile_errors("Sub Main()\n    GoTo Nowhere\nEnd Sub\n").unwrap();
        assert_eq!(msg, "GoTo: label 'nowhere' not found");
    }

    #[test]
    fn goto_to_a_label_declared_later_in_the_same_body_is_not_a_compile_error() {
        assert!(
            compile_errors("Sub Main()\n    GoTo Skip\n    x = 1\nSkip:\n    y = 2\nEnd Sub\n")
                .is_none()
        );
    }

    #[test]
    fn goto_to_a_label_nested_inside_an_if_block_is_not_a_compile_error() {
        // Real VBA GoTo scope is the whole procedure, not the current
        // block — a label inside a sibling `If` branch is a valid target.
        assert!(
            compile_errors(concat!(
                "Sub Main()\n",
                "    If True Then\n",
                "        GoTo Inner\n",
                "    End If\n",
                "    If False Then\n",
                "Inner:\n",
                "        y = 2\n",
                "    End If\n",
                "End Sub\n",
            ))
            .is_none()
        );
    }

    #[test]
    fn on_error_goto_an_undefined_label_is_a_compile_error() {
        let (msg, _) = compile_errors("Sub Main()\n    On Error GoTo Nowhere\nEnd Sub\n").unwrap();
        assert_eq!(msg, "On Error GoTo: label 'nowhere' not found");
    }

    #[test]
    fn on_error_goto_a_real_label_is_not_a_compile_error() {
        assert!(compile_errors(
            "Sub Main()\n    On Error GoTo Handler\n    x = 1\n    Exit Sub\nHandler:\n    y = 2\nEnd Sub\n"
        )
        .is_none());
    }

    #[test]
    fn an_implemented_worksheet_function_is_not_a_compile_error() {
        let msg = compile_errors(
            "Sub Main()\n    x = WorksheetFunction.TextJoin(\",\", True, \"a\", \"b\")\nEnd Sub\n",
        );
        assert!(msg.is_none());
    }

    #[test]
    fn a_call_to_a_name_in_another_module_is_not_flagged_when_registered() {
        let mut others = HashSet::new();
        others.insert("helper".to_string());
        let prog = parse_ok("Sub Main()\n    Call Helper()\nEnd Sub\n");
        assert!(compile_check_errors(&prog, &others).is_none());
    }

    #[test]
    fn a_cross_module_call_is_not_arg_count_checked_since_its_arity_is_unknown_here() {
        // `resolved_user_proc_arity` only ever looks at `prog`'s own
        // subs/funcs — a name registered only via `other_module_names`
        // (this function's only visibility into other modules) has no
        // known arity here, so no arg-count diagnostic can fire for it,
        // regardless of how many arguments the call site actually passes.
        let mut others = HashSet::new();
        others.insert("helper".to_string());
        let prog = parse_ok("Sub Main()\n    Call Helper(1, 2, 3)\nEnd Sub\n");
        assert!(compile_check_errors(&prog, &others).is_none());
    }

    #[test]
    fn first_violation_wins_when_a_program_has_several() {
        // Sub declaration order (Main, then Second) — Main's own undefined
        // call is found before Second's is ever reached.
        let prog = parse_ok(concat!(
            "Sub Main()\n",
            "    Call FirstUndefined()\n",
            "End Sub\n",
            "Sub Second()\n",
            "    Call SecondUndefined()\n",
            "End Sub\n",
        ));
        let (msg, _) = compile_check_errors(&prog, &HashSet::new()).unwrap();
        assert_eq!(msg, "Sub/Function 'firstundefined' not found");
    }

    // ── run_check itself must agree with compile_check_errors — otherwise
    // `elixcee check` can report a program clean that `Vm::run_sub`'s
    // pre-flight pass then refuses to run a single statement of. ──────────

    #[test]
    fn run_check_reports_an_argument_count_mismatch_as_e1008() {
        let diags = run_check(
            "Sub Helper(a, b)\n    x = a + b\nEnd Sub\nSub Main()\n    Call Helper(1)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1008"]);
        assert_eq!(diags[0].kind, "argument_count_mismatch");
        assert_eq!(diags[0].message, "'helper' expects 2 argument(s), got 1");
        assert!(diags[0].location.is_some());
    }

    #[test]
    fn run_check_reports_an_undefined_goto_label_as_e1009() {
        let diags = run_check(
            "Sub Main()\n    GoTo Nowhere\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1009"]);
        assert_eq!(diags[0].kind, "undefined_label");
        assert_eq!(diags[0].message, "GoTo: label 'nowhere' not found");
    }

    #[test]
    fn run_check_reports_an_undefined_on_error_goto_label_as_e1009() {
        let diags = run_check(
            "Sub Main()\n    On Error GoTo Nowhere\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1009"]);
        assert_eq!(diags[0].message, "On Error GoTo: label 'nowhere' not found");
    }

    #[test]
    fn run_check_does_not_double_report_an_undefined_call_as_both_e1002_and_e1008() {
        let diags = run_check(
            "Sub Main()\n    Call DoesNotExist(1, 2, 3)\nEnd Sub\n",
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1002"]);
    }

    #[test]
    fn run_check_finds_every_argument_count_mismatch_not_just_the_first() {
        let diags = run_check(
            concat!(
                "Sub Helper(a, b)\n",
                "    x = a + b\n",
                "End Sub\n",
                "Sub Main()\n",
                "    Call Helper(1)\n",
                "    Call Helper(1, 2, 3)\n",
                "End Sub\n",
            ),
            "f.bas",
            Some("Main"),
        );
        assert_eq!(codes(&diags), vec!["E1008", "E1008"]);
    }

    #[test]
    fn run_check_does_not_flag_a_correct_program_with_the_new_checks() {
        let diags = run_check(
            concat!(
                "Sub Helper(a, b)\n",
                "    x = a + b\n",
                "End Sub\n",
                "Sub Main()\n",
                "    On Error GoTo Handler\n",
                "    Call Helper(1, 2)\n",
                "    GoTo Skip\n",
                "Handler:\n",
                "    y = 1\n",
                "Skip:\n",
                "    z = 2\n",
                "End Sub\n",
            ),
            "f.bas",
            Some("Main"),
        );
        assert!(diags.is_empty());
    }

    #[test]
    fn run_check_and_compile_check_errors_agree_on_the_exact_same_program() {
        // The regression this whole test group exists to prevent: `elixcee
        // check` reporting "ok" for a program `Vm::run_sub`'s pre-flight
        // check would then refuse to run.
        let src =
            "Sub Helper(a, b)\n    x = a + b\nEnd Sub\nSub Main()\n    Call Helper(1)\nEnd Sub\n";
        let diags = run_check(src, "f.bas", Some("Main"));
        let (compile_msg, _) = compile_errors(src).unwrap();
        assert_eq!(diags.len(), 1);
        assert_eq!(diags[0].message, compile_msg);
    }

    // ---- coverage: diagnostics must see through every expression and
    // procedure kind, not just top-level Sub bodies. ----

    fn strict_message(src: &str) -> Option<String> {
        let prog = parser::parse(src).unwrap();
        compile_check_errors_strict(&prog, &HashSet::new()).map(|(m, _)| m)
    }

    #[test]
    fn unknown_function_nested_inside_expressions_is_reported() {
        // Each line hides the unknown call in a different expression shape
        // (unary minus, Not, Cells row/col, Range.Offset, named argument).
        for body in [
            "    x = -Nope(1)\n",
            "    x = Not Nope(1)\n",
            "    x = Cells(Nope(1), 1).Value\n",
            "    x = Cells(1, Nope(1)).Value\n",
            "    x = Range(\"A1\").Offset(Nope(1), 0).Value\n",
            "    x = Range(\"A1\").Offset(0, Nope(1)).Value\n",
            "    x = Len(Nope(1))\n",
        ] {
            let src = format!("Sub Main()\n{body}End Sub\n");
            let diags = run_check(&src, "f.bas", Some("Main"));
            assert!(
                diags
                    .iter()
                    .any(|d| d.code == "E1002" && d.message.contains("nope")),
                "missed nested unknown call in {body:?}: {:?}",
                codes(&diags)
            );
        }
    }

    #[test]
    fn unknown_function_in_function_and_property_bodies_is_reported() {
        let src = "Function F()\n    F = Nope(1)\nEnd Function\nProperty Get P()\n    P = Nope2(1)\nEnd Property\nSub Main()\n    x = F()\nEnd Sub\n";
        let diags = run_check(src, "f.bas", Some("Main"));
        let msgs: Vec<_> = diags.iter().map(|d| d.message.clone()).collect();
        assert!(msgs.iter().any(|m| m.contains("nope")), "{msgs:?}");
        assert!(msgs.iter().any(|m| m.contains("nope2")), "{msgs:?}");
    }

    #[test]
    fn argument_count_mismatch_is_reported_inside_functions_and_properties() {
        let src = "Sub Helper(a, b)\nEnd Sub\nFunction F()\n    Call Helper(1)\n    F = 1\nEnd Function\nProperty Get P()\n    Call Helper(1, 2, 3)\n    P = 1\nEnd Property\nSub Main()\n    x = F()\nEnd Sub\n";
        let diags = run_check(src, "f.bas", Some("Main"));
        assert_eq!(
            diags.iter().filter(|d| d.code == "E1008").count(),
            2,
            "{:?}",
            codes(&diags)
        );
    }

    #[test]
    fn strict_check_is_a_no_op_without_option_explicit() {
        assert_eq!(strict_message("Sub Main()\n    x = y + 1\nEnd Sub\n"), None);
    }

    #[test]
    fn strict_check_covers_function_and_property_bodies() {
        assert_eq!(
            strict_message("Option Explicit\nFunction F()\n    F = missing\nEnd Function\n")
                .as_deref(),
            Some("Variable 'missing' used without declaration under Option Explicit")
        );
        assert_eq!(
            strict_message("Option Explicit\nProperty Get P()\n    P = gone\nEnd Property\n")
                .as_deref(),
            Some("Variable 'gone' used without declaration under Option Explicit")
        );
    }

    #[test]
    fn strict_check_rejects_undeclared_assignment_targets_and_loop_vars() {
        for (body, name) in [
            ("    undeclared = 1\n", "undeclared"),
            ("    For i = 1 To 3\n    Next i\n", "i"),
        ] {
            let src = format!("Option Explicit\nSub Main()\n{body}End Sub\n");
            assert_eq!(
                strict_message(&src),
                Some(format!(
                    "Variable '{name}' used without declaration under Option Explicit"
                )),
                "{body:?}"
            );
        }
    }

    #[test]
    fn strict_check_sees_declarations_in_nested_blocks_and_multi_dim() {
        // Dims nested in If/For/Select/With blocks and `Dim a, b` lists
        // all count as declarations for the whole procedure (VBA scoping).
        let src = concat!(
            "Option Explicit\n",
            "Sub Main()\n",
            "    Dim i As Long, total As Long\n",
            "    If True Then\n",
            "        Dim a As Long\n",
            "    Else\n",
            "        Dim b As Long\n",
            "    End If\n",
            "    For i = 1 To 2\n",
            "        Dim c As Long\n",
            "    Next i\n",
            "    Select Case total\n",
            "        Case 1\n",
            "            Dim d As Long\n",
            "        Case Else\n",
            "            Dim e As Long\n",
            "    End Select\n",
            "    Do While False\n",
            "        Dim f As Long\n",
            "    Loop\n",
            "    Dim arr(3) As Long\n",
            "    total = a + b + c + d + e + f + arr(1)\n",
            "End Sub\n",
        );
        assert_eq!(strict_message(src), None);
    }

    #[test]
    fn strict_check_finds_undeclared_reads_in_every_expression_shape() {
        for (expr, name) in [
            ("-ghost", "ghost"),
            ("Not ghost", "ghost"),
            ("Cells(ghost, 1).Value", "ghost"),
            ("Cells(1, ghost).Value", "ghost"),
            ("Len(ghost)", "ghost"),
            ("Range(\"A1\").Offset(ghost, 0).Value", "ghost"),
            ("Range(\"A1\").Offset(0, ghost).Value", "ghost"),
            ("1 + ghost", "ghost"),
        ] {
            let src = format!("Option Explicit\nSub Main()\n    Dim x\n    x = {expr}\nEnd Sub\n");
            assert_eq!(
                strict_message(&src),
                Some(format!(
                    "Variable '{name}' used without declaration under Option Explicit"
                )),
                "{expr:?}"
            );
        }
    }

    #[test]
    fn strict_check_finds_undeclared_reads_inside_nested_blocks() {
        let src = "Option Explicit\nSub Main()\n    Dim x\n    If True Then\n        x = phantom\n    End If\nEnd Sub\n";
        assert_eq!(
            strict_message(src).as_deref(),
            Some("Variable 'phantom' used without declaration under Option Explicit")
        );
    }
}
