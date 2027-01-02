use std::{
    env, fs, process,
    sync::{
        Arc,
        atomic::{AtomicBool, Ordering},
    },
    thread,
    time::Duration,
};

use elixcee::{
    check, diagnose, diagnoseworkbook,
    diagnostics::{self, ElixceeError},
    formula::FormulaLocale,
    parser, reader, repair, save_workbook_verified, snapshot, testworkbook, validate,
    vm::{DebugAssertPolicy, Variant, Vm, serial_to_display},
};

static CLI_SIGNAL_CANCELLED: AtomicBool = AtomicBool::new(false);

#[cfg(unix)]
unsafe extern "C" {
    fn signal(signal: i32, handler: Option<extern "C" fn(i32)>) -> Option<extern "C" fn(i32)>;
}

#[cfg(unix)]
extern "C" fn handle_cli_signal(_: i32) {
    CLI_SIGNAL_CANCELLED.store(true, Ordering::Relaxed);
}

#[cfg(windows)]
unsafe extern "system" {
    fn SetConsoleCtrlHandler(
        handler: Option<unsafe extern "system" fn(u32) -> i32>,
        add: i32,
    ) -> i32;
}

#[cfg(windows)]
unsafe extern "system" fn handle_cli_signal(_: u32) -> i32 {
    CLI_SIGNAL_CANCELLED.store(true, Ordering::Relaxed);
    1
}

fn install_cli_signal_handlers() {
    #[cfg(unix)]
    unsafe {
        signal(2, Some(handle_cli_signal));
        signal(15, Some(handle_cli_signal));
    }
    #[cfg(windows)]
    unsafe {
        SetConsoleCtrlHandler(Some(handle_cli_signal), 1);
    }
}

fn start_cli_cancellation_watcher(
    cancel_file: Option<String>,
    cancellation: Arc<AtomicBool>,
    stop: Arc<AtomicBool>,
) -> thread::JoinHandle<()> {
    // Observe already-present cancellation synchronously. A small workbook
    // can finish before the watcher thread's first 25 ms poll, which made a
    // pre-existing cancel file nondeterministically ineffective.
    let initially_cancelled = CLI_SIGNAL_CANCELLED.load(Ordering::Relaxed)
        || cancel_file
            .as_deref()
            .is_some_and(|path| std::path::Path::new(path).exists());
    if initially_cancelled {
        cancellation.store(true, Ordering::Relaxed);
    }
    thread::spawn(move || {
        while !stop.load(Ordering::Relaxed) {
            let file_cancelled = cancel_file
                .as_deref()
                .is_some_and(|path| std::path::Path::new(path).exists());
            if CLI_SIGNAL_CANCELLED.load(Ordering::Relaxed) || file_cancelled {
                cancellation.store(true, Ordering::Relaxed);
                break;
            }
            thread::sleep(Duration::from_millis(25));
        }
    })
}

fn usage() -> ! {
    eprintln!(
        "Usage: elixcee <vba_file>... <MacroName> [OPTIONS]\n\
         \n\
         Arguments:\n\
           <vba_file>...  One or more VBA source files (.vbs / .bas / .txt).\n\
         \x20              With more than one, Sub/Function names are shared\n\
         \x20              project-wide; use Module.Sub to disambiguate.\n\
           <MacroName>    Name of the Sub to execute (last argument; may be\n\
         \x20              bare or Module.Sub-qualified)\n\
         \n\
         Options:\n\
           --file <path>    Load cell data from spreadsheet (.xlsx, .xls, .ods, .csv, ...)\n\
           --sheet <name>   Active sheet name (default: first sheet in --file)\n\
           --external-links <preserve|reject>  External-link policy (default: preserve; never fetches URLs)\n\
         --formula-locale <en-US|ja-JP>  Locale for worksheet functions and VBA\n\
         \x20                  text conversions (default: en-US)\n\
           --excel-compat   Behave like Excel where the defaults differ: cells read\n\
         \x20                assigned text as typed input, comparison is Binary,\n\
         \x20                TypeName(1) is Integer, a missing sheet is error 9\n\
           --output <path>  Save result cells to spreadsheet (.xlsx / .xlsm / .ods)\n\
           --trace <id>     Enable bounded redaction-safe execution trace\n\
           --cancel-file <path>  Cancel the run when this host-owned file exists\n\
           --debug-assert <ignore|error>  Headless Debug.Assert policy (default: ignore)\n\
           --input <text>   Answer the next InputBox (repeatable, used in order; unanswered\n\
         \x20                InputBox returns its Default, or \"\" / False)\n\
           --allow-dir <dir>  Let Dir() list files under <dir> only (off by default)\n\
           --workbook <path>  Make another workbook available to Workbooks.Open /\n\
         \x20                Workbooks(\"<file name>\") (repeatable; read into memory,\n\
         \x20                never written back). Other files stay blocked\n\
           --fail-on-unsupported  Fail (E1013) on the first statement elixcee does not\n\
         \x20                model instead of skipping it; skipped statements are\n\
         \x20                otherwise reported (stderr, or \"skipped\" with --json)\n\
           --json           Emit a single JSON object (result or error) instead of plain text\n\
           --version, -V    Print the version number and exit\n\
         \n\
         Subcommands:\n\
           elixcee report <workbook> [--verify] [--macro <name>]... [--sequence] [--expect <workbook>]\n\
           \x20      [--excel-compat] [--html <file>] [--json]\n\
           elixcee report --directory <folder> [--verify] [--html <file>] [--json]\n\
         \x20   Whether the workbook can run without Excel, and why not.\n\
           elixcee check <vba_file>... [--entry <MacroName>] [--json]\n\
         \x20   Static analysis — parse + optional entrypoint check + interactive-call\n\
         \x20   detection, without executing the macro. All positional arguments\n\
         \x20   are files; the entrypoint (if any) is always given via --entry.\n\
           elixcee snapshot <file> [--json] [--external-links <preserve|reject>] [--max-work-units <N>] [--timeout-ms <N>]\n\
         \x20   [--cancel-file <path>]\n\
         \x20   Reads a .xlsx/.ods file directly (no VBA execution) and prints every\n\
         \x20   sheet's non-empty cells — Markdown by default, JSON with --json.\n\
           elixcee audit <file> [--json]\n\
         \x20   Reports formulas that break the pattern around them: a different\n\
         \x20   formula or typed number in a filled block, a gap, a total that stops\n\
         \x20   short, #REF!. Exits 0 with no findings, 1 with some.\n\
           elixcee diff <before> <after> [--json]\n\
         \x20   Lists changed values, formulas, types, formats and structure.\n\
         \x20   Exits 0 when nothing differs, 1 otherwise.\n\
           elixcee validate <file> [--json]\n\
         \x20   Checks an .xlsx/.xlsm package for structural problems that make Excel\n\
         \x20   offer to repair it (content types, relationships, XML, sheet names,\n\
         \x20   row/cell order, style and shared-string indexes, merges, tables).\n\
         \x20   Exits 0 when no errors are found (warnings allowed), 1 with errors.\n\
           elixcee repair <file> [-o <output>] [--force] [--json]\n\
         \x20   Rebuilds a damaged .xlsx/.xlsm (broken ZIP, malformed XML, dangling\n\
         \x20   relationships, bad content types, sheet/row/cell problems) into a new\n\
         \x20   file (default <name>.repaired.xlsx; the input is never changed) and\n\
         \x20   lists every change. Exits 0 when the result validates without errors.\n\
           elixcee convert <input> <output> [--sheet <name>] [--delimiter <c|tab>] [--no-convert] [--bom] [--encoding <name>] [--decimal ,] [--thousands <space|.|'>]\n\
         \x20   Converts between any readable and writable formats (see README).\n\
         \x20   CSV/TSV output holds one sheet's cached values with ISO dates;\n\
         \x20   .tsv/.tab files are tab-separated, others comma-separated.\n\
           elixcee test-workbook <fixture.toml> [--json] [--seed <N>] [--case <N>]\n\
         \x20   Property-based test runner: reruns a macro against a starting\n\
         \x20   workbook many times with generated boundary-value inputs, checking\n\
         \x20   each run for panics/runtime errors/timeouts/Excel error values.\n\
         \x20   --seed overrides the fixture's seed; --case replays a single case.\n\
           elixcee diagnose <vba_file>... <MacroName> --file <path> [--json]\n\
         \x20   Runs the macro once in strict-resolution mode and classifies the\n\
         \x20   first resolution failure (missing worksheet/workbook, array out of\n\
         \x20   bounds) with evidence, instead of only a bare runtime-error string.\n\
           elixcee diagnose-workbook <fixture.toml> [--json] [--seed <N>] [--case <N>] [--cases <N>]\n\
         \x20   Combines test-workbook's generated-case search with diagnose's\n\
         \x20   root-cause classification: reruns the macro under strict-resolution\n\
         \x20   mode across generated cases, reporting the first failing case with\n\
         \x20   root-cause evidence when classifiable. Same fixture/flags as\n\
         \x20   test-workbook, plus --cases to override the fixture's case count."
    );
    process::exit(1);
}

/// A parsed VBA module ready for multi-file resolution: its derived name
/// (from `Attribute VB_Name` if present, else the file stem — lowercased),
/// its source path and text (needed for diagnostic/error locations), and
/// the parsed `Program` itself.
struct LoadedModule {
    name: String,
    path: String,
    source: String,
    program: parser::Program,
}

enum LoadModuleError {
    Io(String),
    Parse {
        message: String,
        span: parser::SourceSpan,
        source: String,
    },
}

fn derive_module_name(path: &str) -> String {
    std::path::Path::new(path)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or(path)
        .to_string()
}

/// Read and parse one `.bas` file into a `LoadedModule`. Shared by both
/// run-mode (which exits immediately on failure — execution can't proceed
/// with a bad module) and `check` mode (which collects a diagnostic and
/// keeps checking the other modules instead).
fn load_one_module(path: &str) -> Result<LoadedModule, LoadModuleError> {
    let code = fs::read_to_string(path)
        .map_err(|e| LoadModuleError::Io(format!("cannot read '{}': {}", path, e)))?;
    let mut program = parser::parse_with_span(&code).map_err(|e| LoadModuleError::Parse {
        message: e.message,
        span: e.span,
        source: code.clone(),
    })?;
    if std::path::Path::new(path)
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("cls"))
    {
        program.is_class_module = true;
        // The parser cannot know that a source without the exported
        // `VERSION ... CLASS` header will later be identified by its `.cls`
        // extension. Reclassify declarations collected provisionally as
        // standard-module variables so class instances receive their fields.
        program.class_fields.append(&mut program.module_variables);
    }
    let name = program
        .module_name
        .clone()
        .unwrap_or_else(|| derive_module_name(path))
        .to_lowercase();
    Ok(LoadedModule {
        name,
        path: path.to_string(),
        source: code,
        program,
    })
}

/// Run-mode's module loader: reads and parses every file in `paths`,
/// exiting the process on the first read/parse failure or on a duplicate
/// module name (execution can't proceed with an incomplete or ambiguous
/// project). Mirrors the single-file io_error/parse_error paths exactly
/// when `paths.len() == 1`.
fn load_modules(paths: &[String], json: bool) -> Vec<LoadedModule> {
    let mut modules: Vec<LoadedModule> = Vec::new();
    for path in paths {
        let module = match load_one_module(path) {
            Ok(m) => m,
            Err(LoadModuleError::Io(msg)) => {
                if json {
                    fail_json(ElixceeError::io_error(msg), &[])
                } else {
                    die(&msg)
                }
            }
            Err(LoadModuleError::Parse {
                message,
                span,
                source,
            }) => {
                let location = diagnostics::locate(&source, path, span);
                if json {
                    fail_json(
                        ElixceeError::parse_error(message).with_location(Some(location)),
                        &[],
                    )
                } else {
                    die(&format!("parse error in '{}': {}", path, message))
                }
            }
        };
        if modules.iter().any(|m: &LoadedModule| m.name == module.name) {
            let msg = format!(
                "duplicate module name '{}' (from '{}') — every module in a project needs a unique name",
                module.name, path,
            );
            if json {
                fail_json(ElixceeError::io_error(msg), &[])
            } else {
                die(&msg)
            }
        }
        modules.push(module);
    }
    modules
}

/// Read and parse each file for `check` mode. Unlike run-mode's loader
/// (which exits on the first read/parse failure, since execution can't
/// proceed at all), a read/parse failure in one module doesn't stop
/// `check` from reporting diagnostics for the others — check's job is a
/// batch of findings, not an all-or-nothing gate. Returns the successfully
/// loaded modules plus any io/parse-error diagnostics collected so far.
fn check_load_modules(paths: &[String]) -> (Vec<LoadedModule>, Vec<check::Diagnostic>) {
    let mut modules = Vec::new();
    let mut diags = Vec::new();
    for path in paths {
        match load_one_module(path) {
            Ok(module) => {
                if modules.iter().any(|m: &LoadedModule| m.name == module.name) {
                    diags.push(check::Diagnostic {
                        severity: "error",
                        code: "E1006",
                        kind: "duplicate_module_name",
                        message: format!(
                            "duplicate module name '{}' (from '{}') — every module in a project needs a unique name",
                            module.name, path,
                        ),
                        location: None,
                    });
                }
                modules.push(module);
            }
            Err(LoadModuleError::Io(msg)) => diags.push(check::Diagnostic {
                severity: "error",
                code: "E3001",
                kind: "io_error",
                message: msg,
                location: None,
            }),
            Err(LoadModuleError::Parse {
                message,
                span,
                source,
            }) => diags.push(check::Diagnostic {
                severity: "error",
                code: "E2001",
                kind: "parse_error",
                message,
                location: Some(diagnostics::locate(&source, path, span)),
            }),
        }
    }
    (modules, diags)
}

/// `elixcee check <vba_file>... [--entry <MacroName>] [--json]` — static
/// analysis, no execution. Kept as a separate small entry point rather than
/// folding into the run-mode arg loop above: it has its own (looser)
/// argument shape (every positional is a file; the entrypoint, if any, is
/// always `--entry`, never positional — unlike run-mode, `check`'s
/// entrypoint is optional, so a positional macro name would be ambiguous
/// against a project with 2+ files and no desired entrypoint check) and its
/// own output shape (a diagnostics list, not a single result/error).
fn run_check_command(args: &[String]) -> ! {
    let mut vba_files: Vec<String> = Vec::new();
    let mut macro_name: Option<String> = None;
    let mut json = false;

    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "--json" => json = true,
            "--entry" => {
                i += 1;
                macro_name = args
                    .get(i)
                    .cloned()
                    .or_else(|| die("--entry requires a name"));
            }
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ => vba_files.push(args[i].clone()),
        }
        i += 1;
    }
    if vba_files.is_empty() {
        usage();
    }

    let (modules, mut diags) = check_load_modules(&vba_files);

    for module in &modules {
        for name in parser::find_type_collisions(&module.program) {
            let location = module
                .program
                .type_defs
                .iter()
                .find(|type_def| type_def.name == name)
                .map(|type_def| diagnostics::locate(&module.source, &module.path, type_def.span));
            diags.push(check::Diagnostic {
                severity: "error",
                code: "E1012",
                kind: "duplicate_type",
                message: format!(
                    "duplicate Type '{}' in module '{}' — UDT declarations must be unique",
                    name, module.name
                ),
                location,
            });
        }
    }

    if modules.len() > 1 {
        let project: Vec<(String, parser::Program)> = modules
            .iter()
            .map(|m| (m.name.clone(), m.program.clone()))
            .collect();

        for (name, mods) in parser::find_cross_module_sub_collisions(&project) {
            diags.push(check::Diagnostic {
                severity: "error",
                code: "E1005",
                kind: "duplicate_sub_or_function",
                message: format!(
                    "duplicate Sub '{}' across modules '{}'",
                    name,
                    mods.join("', '")
                ),
                location: None,
            });
        }
        for (name, mods) in parser::find_cross_module_func_collisions(&project) {
            diags.push(check::Diagnostic {
                severity: "error",
                code: "E1005",
                kind: "duplicate_sub_or_function",
                message: format!(
                    "duplicate Function '{}' across modules '{}'",
                    name,
                    mods.join("', '")
                ),
                location: None,
            });
        }
        for m in &modules {
            let mut others: std::collections::HashSet<String> = std::collections::HashSet::new();
            for other in &modules {
                if other.name != m.name && !other.program.is_class_module {
                    others.extend(other.program.subs.iter().map(|s| s.name.clone()));
                    others.extend(other.program.funcs.iter().map(|f| f.name.clone()));
                }
            }
            diags.extend(check::run_check_in_project(
                &m.source, &m.path, None, &others,
            ));
        }

        if let Some(ref name) = macro_name
            && matches!(
                parser::resolve_entrypoint(&project, name),
                parser::EntrypointResolution::NotFound
            )
        {
            diags.push(check::Diagnostic {
                severity: "error",
                code: "E1002",
                kind: "undefined_sub_or_function",
                message: format!("Sub '{}' not found", name),
                location: None,
            });
        }
    } else if let Some(m) = modules.first() {
        diags.extend(check::run_check(&m.source, &m.path, macro_name.as_deref()));
    }

    let ok = check::all_ok(&diags);

    if json {
        println!("{}", check::diagnostics_to_json(&diags));
    } else if diags.is_empty() {
        println!("ok");
    } else {
        for d in &diags {
            let loc = d
                .location
                .as_ref()
                .map(|l| format!(" ({}:{}:{})", l.file, l.line, l.column))
                .unwrap_or_default();
            println!("{} {} {}: {}{}", d.severity, d.code, d.kind, d.message, loc);
        }
    }
    process::exit(if ok { 0 } else { 1 });
}

/// The delimiter for a path: a tab for `.tsv`/`.tab`, a semicolon when
/// numbers use a decimal comma (as European Excel writes CSV), else a comma.
fn default_delimiter(path: &str, decimal: char) -> char {
    match elixcee::delimited::delimiter_for_path(path) {
        ',' if decimal == ',' => ';',
        d => d,
    }
}

/// Load any readable workbook and save it in the format `output` names.
fn convert_workbook(input: &str, output: &str, sheet: Option<&str>) -> Result<String, String> {
    let mut vm = elixcee::vm::Vm::new();
    let sheets = vm.load_workbook_file(input)?;
    if let Some(sheet) = sheet {
        vm.set_active_sheet(&sheet.to_lowercase())?;
    }
    elixcee::save_workbook(&vm, output)?;
    Ok(format!("{} sheet(s)", sheets.len()))
}

/// `elixcee convert <input> <output>`: between any readable and writable
/// formats. The direction and the delimiter come from the file
/// extensions (`.tsv`/`.tab` are tab-separated) unless `--delimiter` is given.
/// `elixcee decrypt in.xlsx out.xlsx`, the password from `ELIXCEE_PASSWORD`
/// or the first line of stdin, so it stays out of the process list.
#[cfg(feature = "decrypt")]
fn run_decrypt_command(args: &[String]) -> ! {
    let result = (|| -> Result<(), String> {
        let [input, output] = args else {
            return Err("usage: elixcee decrypt <encrypted.xlsx> <out.xlsx>".to_string());
        };
        let password = match std::env::var("ELIXCEE_PASSWORD") {
            Ok(password) => password,
            Err(_) => {
                let mut line = String::new();
                std::io::stdin()
                    .read_line(&mut line)
                    .map_err(|e| e.to_string())?;
                line.trim_end_matches(['\r', '\n']).to_string()
            }
        };
        let data = std::fs::read(input).map_err(|e| format!("{input}: {e}"))?;
        let plain = elixcee::reader::decrypt_workbook(&data, &password)?;
        // The plain copy is never written over an existing file.
        let mut file = std::fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(output)
            .map_err(|e| format!("{output}: {e}"))?;
        std::io::Write::write_all(&mut file, &plain).map_err(|e| format!("{output}: {e}"))
    })();
    match result {
        Ok(()) => std::process::exit(0),
        Err(error) => {
            eprintln!("{error}");
            std::process::exit(1);
        }
    }
}

fn run_convert_command(args: &[String]) -> ! {
    use elixcee::delimited;
    let mut paths: Vec<String> = Vec::new();
    let mut sheet: Option<String> = None;
    let mut delimiter: Option<char> = None;
    let mut convert = true;
    let mut bom = false;
    let mut encoding: Option<String> = None;
    let mut decimal = '.';
    let mut thousands: Option<char> = None;
    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "--sheet" => {
                i += 1;
                sheet = Some(
                    args.get(i)
                        .cloned()
                        .unwrap_or_else(|| die("--sheet requires a name")),
                );
            }
            "--delimiter" => {
                i += 1;
                let value = args
                    .get(i)
                    .unwrap_or_else(|| die("--delimiter requires a value"));
                delimiter = Some(match value.as_str() {
                    "tab" | "\\t" | "\t" => '\t',
                    "comma" => ',',
                    "semicolon" => ';',
                    other => {
                        let mut chars = other.chars();
                        match (chars.next(), chars.next()) {
                            (Some(c), None) if !matches!(c, '"' | '\r' | '\n') => c,
                            _ => die("--delimiter takes one character, or tab/comma/semicolon"),
                        }
                    }
                });
            }
            "--no-convert" => convert = false,
            "--bom" => bom = true,
            "--encoding" => {
                i += 1;
                encoding = Some(
                    args.get(i)
                        .cloned()
                        .unwrap_or_else(|| die("--encoding requires a name such as shift_jis")),
                );
            }
            "--decimal" => {
                i += 1;
                decimal = match args.get(i).map(String::as_str) {
                    Some("," | "comma") => ',',
                    Some("." | "point" | "dot") => '.',
                    _ => die("--decimal takes , (comma) or . (point)"),
                };
            }
            "--thousands" => {
                i += 1;
                thousands = match args.get(i).map(String::as_str) {
                    Some("space" | " ") => Some(' '),
                    Some("." | "point" | "dot") => Some('.'),
                    Some("," | "comma") => Some(','),
                    Some("'" | "apostrophe") => Some('\''),
                    Some("none") => None,
                    _ => die("--thousands takes space, ., , or '"),
                };
            }
            a if a.starts_with('-') && a.len() > 1 => die(&format!("unknown option: {}", a)),
            _ => paths.push(args[i].clone()),
        }
        i += 1;
    }
    let [input, output] = <[String; 2]>::try_from(paths)
        .unwrap_or_else(|_| die("convert takes an input and an output file"));
    let text_input = delimited::is_text_path(&input);
    let xlsx_output = std::path::Path::new(&output)
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| {
            ["xlsx", "xlsm", "xltx", "xltm"]
                .iter()
                .any(|known| e.eq_ignore_ascii_case(known))
        });
    let options = |path: &str| delimited::TextOptions {
        delimiter: delimiter.unwrap_or_else(|| default_delimiter(path, decimal)),
        convert,
        bom,
        encoding: encoding.clone(),
        decimal,
        thousands,
    };
    // Gnumeric keeps no formula results: calculate them in a temporary .xlsx
    // before writing text, which holds values only.
    let calculated = (delimited::is_text_path(&output)
        && elixcee::reader::lacks_cached_values(&input))
    .then(|| {
        std::env::temp_dir()
            .join(format!("elixcee-convert-{}.xlsx", process::id()))
            .to_string_lossy()
            .into_owned()
    });
    let result = if delimited::is_text_path(&output) {
        let source = match &calculated {
            Some(temporary) => convert_workbook(&input, temporary, None).map(|_| temporary),
            None => Ok(&input),
        };
        let written = source.and_then(|source| {
            delimited::xlsx_to_delimited(source, &output, sheet.as_deref(), &options(&output))
                .map(|rows| format!("{rows} row(s)"))
        });
        if let Some(temporary) = &calculated {
            let _ = std::fs::remove_file(temporary);
        }
        written
    } else if text_input && xlsx_output {
        if sheet.is_some() {
            die("--sheet applies to workbook input only");
        }
        delimited::delimited_to_xlsx(&input, &output, &options(&input))
            .map(|rows| format!("{rows} row(s)"))
    } else {
        if !convert || bom || encoding.is_some() || decimal != '.' || thousands.is_some() {
            die(
                "--no-convert, --bom, --encoding, --decimal and --thousands apply to CSV/TSV conversions",
            );
        }
        convert_workbook(&input, &output, sheet.as_deref())
    };
    match result {
        Ok(summary) => {
            eprintln!("{input} -> {output}: {summary}");
            process::exit(0);
        }
        Err(message) => {
            eprintln!("error: {message}");
            process::exit(1);
        }
    }
}

/// `elixcee report`: what running a workbook, or every workbook in a folder,
/// without Excel would take. Exit status 0 when nothing has to change, 1
/// otherwise, 2 when a file cannot be read.
fn run_report_command(args: &[String]) -> ! {
    use elixcee::report::{self, VerifyOptions};
    let mut json = false;
    let mut verify = false;
    let mut directory = false;
    let mut html: Option<String> = None;
    let mut options = VerifyOptions::default();
    let mut path: Option<String> = None;
    let mut args = args.iter();
    while let Some(arg) = args.next() {
        let mut value = || {
            args.next()
                .cloned()
                .unwrap_or_else(|| die(&format!("{arg} requires a value")))
        };
        match arg.as_str() {
            "--json" => json = true,
            "--verify" => verify = true,
            "--macro" => {
                options.macros.push(value());
                verify = true;
            }
            "--excel-compat" => {
                options.excel_compat = true;
                verify = true;
            }
            "--expect" => {
                options.expected = Some(value());
                verify = true;
            }
            "--sequence" => options.sequence = true,
            "--directory" => directory = true,
            "--html" => html = Some(value()),
            "--formula-locale" => {
                options.formula_locale = value()
                    .parse()
                    .unwrap_or_else(|_| die("--formula-locale takes en-US or ja-JP"));
            }
            "--timeout-seconds" => {
                let seconds = value()
                    .parse()
                    .unwrap_or_else(|_| die("--timeout-seconds takes a whole number"));
                options.timeout = std::time::Duration::from_secs(seconds);
            }
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ if path.is_none() => path = Some(arg.clone()),
            _ => die("report takes exactly one file or folder"),
        }
    }
    let path = path.unwrap_or_else(|| die("report requires a file"));
    if directory && (!options.macros.is_empty() || options.expected.is_some()) {
        die("--macro and --expect cannot be used with --directory");
    }
    if options.expected.is_some() && options.macros.is_empty() {
        die("--expect needs --macro");
    }
    if options.expected.is_some() && options.macros.len() > 1 && !options.sequence {
        die("--expect with several macros needs --sequence");
    }
    let verify = verify.then_some(&options);
    let entries = if directory {
        report::assess_directory(&path, verify)
    } else {
        report::assess(&path, verify).map(|assessment| {
            vec![report::Entry {
                path: path.clone(),
                outcome: Ok(assessment),
            }]
        })
    };
    let entries = match entries {
        Ok(entries) => entries,
        Err(message) => {
            if json {
                println!(
                    "{{\"ok\":false,\"error\":{}}}",
                    elixcee::diagnostics::json_string(&message)
                );
            } else {
                eprintln!("error: {message}");
            }
            process::exit(2);
        }
    };
    if let Some(file) = html {
        // The workbooks themselves are never written.
        let lower = file.to_ascii_lowercase();
        if !(lower.ends_with(".html") || lower.ends_with(".htm")) {
            die("--html takes a file ending in .html");
        }
        if let Err(e) = std::fs::write(&file, report::to_html(&entries)) {
            die(&format!("cannot write '{file}': {e}"));
        }
    }
    match entries.as_slice() {
        [
            report::Entry {
                outcome: Ok(one), ..
            },
        ] if !directory => {
            if json {
                println!("{}", one.to_json());
            } else {
                print!("{}", one.to_plain_text());
            }
        }
        _ if json => println!("{}", report::directory_json(&entries)),
        _ => print!("{}", report::directory_text(&entries)),
    }
    let code = entries
        .iter()
        .map(|entry| match entry.verdict() {
            "ready" | "review" | "verified" => 0,
            "unreadable" => 2,
            _ => 1,
        })
        .max()
        .unwrap_or(0);
    process::exit(code);
}

/// `elixcee diff <before> <after> [--json]`. Exit status 0 when the two hold
/// the same, 1 when they differ, 2 when a file cannot be read.
fn run_diff_command(args: &[String]) -> ! {
    let mut json = false;
    let mut paths: Vec<&str> = Vec::new();
    for arg in args {
        match arg.as_str() {
            "--json" => json = true,
            a if a.starts_with('-') => die(&format!("unknown option: {a}")),
            _ => paths.push(arg),
        }
    }
    let [before, after] = paths[..] else {
        die("diff takes two files")
    };
    let (old_path, new_path) = (before, after);
    let mut before = open_for_analysis(old_path, json);
    let mut after = open_for_analysis(new_path, json);
    let mut report = elixcee::analysis::diff(&mut before, &mut after);
    let checked = elixcee::analysis::diff_packages(&mut report, old_path, new_path);
    if json {
        // `package_checked` is false when the files are not `.xlsx`/`.xlsm`, so
        // rules, charts and lost parts were not compared.
        let mut out = report.to_json();
        out.pop();
        println!("{out},\"package_checked\":{checked}}}");
    } else {
        for c in &report.changes {
            let place = match (c.sheet.as_str(), c.at.as_str()) {
                ("", at) => at.to_string(),
                (sheet, "") => sheet.to_string(),
                (sheet, at) => format!("{sheet}!{at}"),
            };
            println!(
                "{} {place}: {} -> {}",
                c.kind,
                c.before.as_deref().unwrap_or("(none)"),
                c.after.as_deref().unwrap_or("(none)")
            );
        }
        println!("{} difference(s)", report.total());
    }
    process::exit(i32::from(!report.is_empty()));
}

fn open_for_analysis(path: &str, json: bool) -> Vm {
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    if let Err(message) = vm.load_workbook_file(path) {
        if json {
            println!(
                "{{\"ok\":false,\"error\":{}}}",
                elixcee::diagnostics::json_string(&message)
            );
        } else {
            eprintln!("error: {message}");
        }
        process::exit(2);
    }
    vm
}

/// `elixcee audit <file> [--json]`: formulas that break their surrounding
/// pattern. Exit status 0 without findings, 1 with some, 2 when the file
/// cannot be read.
fn run_audit_command(args: &[String]) -> ! {
    let mut json = false;
    let mut path: Option<&str> = None;
    for arg in args {
        match arg.as_str() {
            "--json" => json = true,
            a if a.starts_with('-') => die(&format!("unknown option: {a}")),
            _ if path.is_none() => path = Some(arg),
            _ => die("audit takes exactly one file"),
        }
    }
    let path = path.unwrap_or_else(|| die("audit requires a file"));
    let vm = open_for_analysis(path, json);
    let report = elixcee::analysis::audit(&vm);
    if json {
        println!("{}", report.to_json());
    } else {
        for f in &report.findings {
            println!(
                "{}: {}!{} [{}] {}{}",
                f.severity,
                f.sheet,
                f.cell,
                f.code,
                f.message,
                f.suggestion
                    .as_deref()
                    .map_or_else(String::new, |s| format!(" (expected {s})"))
            );
        }
        println!(
            "{} finding(s) in {} formula(s), {} not parsed",
            report.total, report.formulas, report.unparsed
        );
    }
    process::exit(i32::from(report.total > 0));
}

/// `elixcee validate <file> [--json]`: structural checks for Excel repair
/// prompts. Exit status 0 without errors, 1 with errors, 2 when the file
/// cannot be read as a package.
fn run_validate_command(args: &[String]) -> ! {
    let mut json = false;
    let mut path: Option<String> = None;
    for arg in args {
        match arg.as_str() {
            "--json" => json = true,
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ if path.is_none() => path = Some(arg.clone()),
            _ => die("validate takes exactly one file"),
        }
    }
    let path = path.unwrap_or_else(|| die("validate requires a file"));
    let findings = match validate::validate_path(&path) {
        Ok(findings) => findings,
        Err(message) => {
            if json {
                println!(
                    "{{\"ok\":false,\"error\":{}}}",
                    elixcee::diagnostics::json_string(&message)
                );
            } else {
                eprintln!("error: {message}");
            }
            process::exit(2);
        }
    };
    let errors = findings
        .iter()
        .filter(|f| f.severity == validate::Severity::Error)
        .count();
    let warnings = findings.len() - errors;
    if json {
        let items: Vec<String> = findings
            .iter()
            .map(|f| {
                format!(
                    "{{\"severity\":\"{}\",\"part\":{},\"code\":\"{}\",\"message\":{}}}",
                    f.severity.as_str(),
                    elixcee::diagnostics::json_string(&f.part),
                    f.code,
                    elixcee::diagnostics::json_string(&f.message)
                )
            })
            .collect();
        println!(
            "{{\"ok\":{},\"errors\":{errors},\"warnings\":{warnings},\"findings\":[{}]}}",
            errors == 0,
            items.join(",")
        );
    } else {
        for f in &findings {
            println!(
                "{:<7} {}  [{}] {}",
                f.severity.as_str(),
                f.part,
                f.code,
                f.message
            );
        }
        println!("{path}: {errors} error(s), {warnings} warning(s)");
    }
    process::exit(if errors == 0 { 0 } else { 1 });
}

/// `elixcee repair <file> [-o <output>] [--force] [--json]`: rebuilds a
/// damaged package into a new file. Exit status 0 when the result validates
/// without errors, 1 when errors remain (the output is still written), 2 when
/// nothing could be recovered or the output could not be written.
fn run_repair_command(args: &[String]) -> ! {
    let mut json = false;
    let mut force = false;
    let mut input: Option<String> = None;
    let mut output: Option<String> = None;
    let mut iter = args.iter();
    while let Some(arg) = iter.next() {
        match arg.as_str() {
            "--json" => json = true,
            "--force" => force = true,
            "-o" | "--output" => {
                output = Some(
                    iter.next()
                        .cloned()
                        .unwrap_or_else(|| die("--output requires a path")),
                )
            }
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ if input.is_none() => input = Some(arg.clone()),
            _ => die("repair takes exactly one input file"),
        }
    }
    let input = input.unwrap_or_else(|| die("repair requires a file"));
    let output = output.unwrap_or_else(|| repair::default_output_path(&input));
    let outcome = match repair::repair_path(&input, &output, force) {
        Ok(outcome) => outcome,
        Err(message) => {
            if json {
                println!(
                    "{{\"ok\":false,\"error\":{}}}",
                    elixcee::diagnostics::json_string(&message)
                );
            } else {
                eprintln!("error: {message}");
            }
            process::exit(2);
        }
    };
    let errors = outcome.remaining_errors();
    let before_errors = outcome.before.as_ref().map(|f| {
        f.iter()
            .filter(|f| f.severity == validate::Severity::Error)
            .count()
    });
    let finding_json = |f: &validate::Finding| {
        format!(
            "{{\"severity\":\"{}\",\"part\":{},\"code\":\"{}\",\"message\":{}}}",
            f.severity.as_str(),
            elixcee::diagnostics::json_string(&f.part),
            f.code,
            elixcee::diagnostics::json_string(&f.message)
        )
    };
    if json {
        let actions: Vec<String> = outcome
            .actions
            .iter()
            .map(|a| {
                format!(
                    "{{\"part\":{},\"code\":\"{}\",\"message\":{}}}",
                    elixcee::diagnostics::json_string(&a.part),
                    a.code,
                    elixcee::diagnostics::json_string(&a.message)
                )
            })
            .collect();
        let remaining: Vec<String> = outcome.remaining.iter().map(finding_json).collect();
        println!(
            "{{\"ok\":{},\"output\":{},\"errors_before\":{},\"errors\":{errors},\"actions\":[{}],\"remaining\":[{}]}}",
            errors == 0,
            elixcee::diagnostics::json_string(&output),
            before_errors.map_or("null".to_string(), |n| n.to_string()),
            actions.join(","),
            remaining.join(",")
        );
    } else {
        if outcome.actions.is_empty() {
            println!("nothing needed repairing");
        }
        for a in &outcome.actions {
            let part = if a.part.is_empty() {
                "(package)"
            } else {
                &a.part
            };
            println!("fixed   {part}  [{}] {}", a.code, a.message);
        }
        for f in &outcome.remaining {
            println!(
                "{:<7} {}  [{}] {}",
                f.severity.as_str(),
                f.part,
                f.code,
                f.message
            );
        }
        let before = match before_errors {
            Some(n) => format!("{n} error(s) before"),
            None => "not readable as a ZIP before".to_string(),
        };
        println!(
            "{output}: {} change(s); {before}, {errors} after",
            outcome.actions.len()
        );
    }
    process::exit(if errors == 0 { 0 } else { 1 });
}

/// `elixcee snapshot <file> [--json]` — reads a `.xlsx`/`.ods` workbook file
/// directly (no VBA execution, same "inspect, don't execute" posture as
/// `check`) and renders every sheet's non-empty cells as JSON (authoritative)
/// or Markdown (default, for display). See `elixcee::snapshot` for the
/// output-shape details and the `stable_id`/`sheet_id` design rationale.
fn run_snapshot_command(args: &[String]) -> ! {
    let mut path: Option<String> = None;
    let mut json = false;
    let mut max_work_units = None;
    let mut timeout_ms = None;
    let mut cancel_file = None;
    let mut external_links = reader::ExternalLinksPolicy::Preserve;

    let mut index = 0;
    while index < args.len() {
        match args[index].as_str() {
            "--json" => json = true,
            "--max-work-units" => {
                index += 1;
                let value = args
                    .get(index)
                    .unwrap_or_else(|| die("--max-work-units requires a positive integer"));
                max_work_units = Some(
                    value
                        .parse::<u64>()
                        .unwrap_or_else(|_| die("--max-work-units requires a positive integer")),
                );
            }
            "--timeout-ms" => {
                index += 1;
                let value = args
                    .get(index)
                    .unwrap_or_else(|| die("--timeout-ms requires a positive integer"));
                timeout_ms = Some(
                    value
                        .parse::<u64>()
                        .unwrap_or_else(|_| die("--timeout-ms requires a positive integer")),
                );
            }
            "--cancel-file" => {
                index += 1;
                cancel_file = Some(
                    args.get(index)
                        .unwrap_or_else(|| die("--cancel-file requires a path"))
                        .clone(),
                );
            }
            "--external-links" => {
                index += 1;
                let value = args
                    .get(index)
                    .unwrap_or_else(|| die("--external-links requires preserve or reject"));
                external_links = parse_external_links_policy(value);
            }
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ if path.is_none() => path = Some(args[index].clone()),
            _ => die("snapshot takes exactly one file"),
        }
        index += 1;
    }
    let Some(path) = path else { usage() };

    let cancellation = Arc::new(AtomicBool::new(false));
    let watcher_stop = Arc::new(AtomicBool::new(false));
    let watcher = start_cli_cancellation_watcher(
        cancel_file,
        Arc::clone(&cancellation),
        watcher_stop.clone(),
    );
    let options = reader::ReadOptions {
        max_work_units: max_work_units.or(Some(reader::DEFAULT_READ_MAX_WORK_UNITS)),
        timeout_ms,
        cancellation: Some(Arc::clone(&cancellation)),
        external_links,
        limits: reader::ReadLimits::default(),
    };
    let read_result = reader::read_workbook_with_options(&path, &options);
    watcher_stop.store(true, Ordering::Relaxed);
    let _ = watcher.join();
    match read_result {
        Ok(sheets) => {
            if json {
                println!("{}", snapshot::to_json(&path, &sheets));
            } else {
                println!("{}", snapshot::to_markdown(&path, &sheets));
            }
            process::exit(0);
        }
        Err(msg) => {
            if json {
                fail_json(ElixceeError::io_error(msg), &[]);
            } else {
                die(&msg);
            }
        }
    }
}

/// Resolves a fixture-relative path: absolute paths are used as-is;
/// relative paths are resolved against the fixture `.toml`'s own directory
/// (not the process's CWD), so a fixture is portable regardless of where
/// `elixcee test-workbook` is invoked from.
fn resolve_relative(base_dir: &std::path::Path, path: &str) -> String {
    let p = std::path::Path::new(path);
    if p.is_absolute() {
        path.to_string()
    } else {
        base_dir.join(p).to_string_lossy().into_owned()
    }
}

/// `elixcee test-workbook <fixture.toml> [--json] [--seed <N>] [--case <N>]`
/// — Milestone B5a's property-based workbook test runner. See
/// `elixcee::testworkbook` for the fixture schema and execution model.
/// Arguments of `test-workbook` and `diagnose-workbook`.
struct FixtureArgs {
    path: String,
    json: bool,
    seed: Option<u64>,
    case: Option<u64>,
    cases: Option<u64>,
}

fn parse_fixture_args(command: &str, args: &[String], allow_cases: bool) -> FixtureArgs {
    let mut path: Option<String> = None;
    let mut json = false;
    let mut seed: Option<u64> = None;
    let mut case: Option<u64> = None;
    let mut cases: Option<u64> = None;

    let mut i = 0;
    while i < args.len() {
        let number = |i: &mut usize| {
            let flag = &args[*i];
            *i += 1;
            let value = args
                .get(*i)
                .unwrap_or_else(|| die(&format!("{flag} requires a number")));
            Some(
                value
                    .parse()
                    .unwrap_or_else(|_| die(&format!("{flag} must be a non-negative integer"))),
            )
        };
        match args[i].as_str() {
            "--json" => json = true,
            "--seed" => seed = number(&mut i),
            "--case" => case = number(&mut i),
            "--cases" if allow_cases => cases = number(&mut i),
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ if path.is_none() => path = Some(args[i].clone()),
            _ => die(&format!("{command} takes exactly one fixture file")),
        }
        i += 1;
    }
    let Some(path) = path else { usage() };
    FixtureArgs {
        path,
        json,
        seed,
        case,
        cases,
    }
}

/// A fixture with its modules parsed and its workbook path resolved.
struct LoadedFixture {
    fixture: testworkbook::Fixture,
    programs: Vec<(String, parser::Program)>,
    workbook_path: String,
}

fn load_fixture(fixture_path: &str, json: bool) -> LoadedFixture {
    let text = match fs::read_to_string(fixture_path) {
        Ok(t) => t,
        Err(e) => {
            let msg = format!("cannot read '{}': {}", fixture_path, e);
            if json {
                fail_json(ElixceeError::io_error(msg), &[])
            } else {
                die(&msg)
            }
        }
    };
    let fixture = match testworkbook::parse_fixture(&text) {
        Ok(f) => f,
        Err(e) => {
            let msg = format!("invalid fixture '{}': {}", fixture_path, e);
            if json {
                fail_json(ElixceeError::io_error(msg), &[])
            } else {
                die(&msg)
            }
        }
    };

    let base_dir = std::path::Path::new(fixture_path)
        .parent()
        .unwrap_or_else(|| std::path::Path::new("."));
    let workbook_path = resolve_relative(base_dir, &fixture.workbook);
    let vba_paths: Vec<String> = fixture
        .vba_files
        .iter()
        .map(|f| resolve_relative(base_dir, f))
        .collect();
    if vba_paths.is_empty() {
        let msg = format!(
            "fixture '{}': vba_files must list at least one .bas file",
            fixture_path
        );
        if json {
            fail_json(ElixceeError::io_error(msg), &[])
        } else {
            die(&msg)
        }
    }

    let modules = load_modules(&vba_paths, json);
    let programs: Vec<(String, parser::Program)> = modules
        .iter()
        .map(|m| (m.name.clone(), m.program.clone()))
        .collect();

    LoadedFixture {
        fixture,
        programs,
        workbook_path,
    }
}

fn run_test_workbook_command(args: &[String]) -> ! {
    let args = parse_fixture_args("test-workbook", args, false);
    let loaded = load_fixture(&args.path, args.json);
    match testworkbook::run_fixture(
        &loaded.fixture,
        &loaded.programs,
        &loaded.workbook_path,
        args.seed,
        args.case,
        None,
        false,
    ) {
        Ok(result) => {
            let ok = matches!(result, testworkbook::FixtureResult::Passed { .. });
            if args.json {
                println!("{}", testworkbook::to_json(&result));
            } else {
                println!("{}", testworkbook::to_plain_text(&result));
            }
            process::exit(if ok { 0 } else { 1 });
        }
        Err(e) => {
            if args.json {
                fail_json(ElixceeError::io_error(e), &[])
            } else {
                die(&e)
            }
        }
    }
}

/// `elixcee diagnose-workbook <fixture.toml> [--json] [--seed N] [--case N]
/// [--cases N]` — Milestone B6d: reuses `test-workbook`'s (B5a) generated
/// case search, run with `Vm::strict_resolution` on, and enriches whichever
/// failures are classifiable with `diagnose`'s (B6a–B6c2) root-cause
/// machinery. Same fixture format and flags as `test-workbook`, plus a new
/// `--cases N` override (scoped to this subcommand only — the fixture's own
/// `cases` field is still what `test-workbook` itself honors).
fn run_diagnose_workbook_command(args: &[String]) -> ! {
    let args = parse_fixture_args("diagnose-workbook", args, true);
    let loaded = load_fixture(&args.path, args.json);
    match testworkbook::run_fixture(
        &loaded.fixture,
        &loaded.programs,
        &loaded.workbook_path,
        args.seed,
        args.case,
        args.cases,
        true,
    ) {
        Ok(result) => {
            let ok = matches!(result, testworkbook::FixtureResult::Passed { .. });
            if args.json {
                println!("{}", diagnoseworkbook::to_json(&result));
            } else {
                println!("{}", diagnoseworkbook::to_plain_text(&result));
            }
            process::exit(if ok { 0 } else { 1 });
        }
        Err(e) => {
            if args.json {
                fail_json(ElixceeError::io_error(e), &[])
            } else {
                die(&e)
            }
        }
    }
}

/// `elixcee diagnose <vba_file>... <MacroName> --file <workbook> [--json]`
/// — Milestone B6a's resolution-failure diagnosis. See `elixcee::diagnose`
/// for the strict-resolution execution model and JSON `root_causes` shape.
/// Entrypoint is mandatory (unlike `check`), so — same reasoning as run
/// mode — the last positional argument is the macro name, everything
/// before it a source file; no `--entrypoint` flag.
fn run_diagnose_command(args: &[String]) -> ! {
    let mut vba_paths: Vec<String> = Vec::new();
    let mut workbook_path: Option<String> = None;
    let mut json = false;

    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "--file" => {
                i += 1;
                workbook_path = Some(
                    args.get(i)
                        .cloned()
                        .unwrap_or_else(|| die("--file requires a path")),
                );
            }
            "--json" => json = true,
            a if a.starts_with('-') => die(&format!("unknown option: {}", a)),
            _ => vba_paths.push(args[i].clone()),
        }
        i += 1;
    }
    if vba_paths.is_empty() {
        usage();
    }
    let entrypoint = vba_paths.pop().unwrap();
    if vba_paths.is_empty() {
        usage();
    }
    let Some(workbook_path) = workbook_path else {
        usage()
    };

    let modules = load_modules(&vba_paths, json);
    let programs: Vec<(String, parser::Program)> = modules
        .iter()
        .map(|m| (m.name.clone(), m.program.clone()))
        .collect();

    match diagnose::run_diagnosis(&programs, &workbook_path, &entrypoint) {
        Ok(diag) => {
            // Same single-module-only location convention as run-mode
            // (see the comment at its own `current_span` use) — a
            // `SourceSpan` carries no module id, so a multi-module run
            // reports `location: None` rather than risk pointing at the
            // wrong module's source.
            let location = if modules.len() == 1 {
                diag.span
                    .map(|span| diagnostics::locate(&modules[0].source, &modules[0].path, span))
            } else {
                None
            };
            let copy_location = if modules.len() == 1 {
                diag.copy_span
                    .map(|span| diagnostics::locate(&modules[0].source, &modules[0].path, span))
            } else {
                None
            };
            let ok = diag.ok;
            if json {
                println!(
                    "{}",
                    diagnose::to_json(&diag, location.as_ref(), copy_location.as_ref())
                );
            } else {
                println!(
                    "{}",
                    diagnose::to_plain_text(&diag, location.as_ref(), copy_location.as_ref())
                );
            }
            process::exit(if ok { 0 } else { 1 });
        }
        Err(e) if e == "workbook has no sheets" => {
            if json {
                fail_json(ElixceeError::sheet_setup_error(e), &[])
            } else {
                die(&e)
            }
        }
        Err(e) => {
            if json {
                fail_json(ElixceeError::io_error(e), &[])
            } else {
                die(&e)
            }
        }
    }
}

fn die(msg: &str) -> ! {
    eprintln!("error: {}", msg);
    process::exit(1);
}

fn parse_external_links_policy(value: &str) -> reader::ExternalLinksPolicy {
    match value.to_ascii_lowercase().as_str() {
        "preserve" => reader::ExternalLinksPolicy::Preserve,
        "reject" => reader::ExternalLinksPolicy::Reject,
        "drop" => reader::ExternalLinksPolicy::Drop,
        _ => die("--external-links must be preserve, reject, or drop"),
    }
}

/// Print the `--json` error object to stdout and exit(1). Kept separate from
/// `die()` (which writes to stderr) so a `--json` run always emits exactly
/// one JSON object on stdout, success or failure. `messages` should be
/// `vm.take_messages()` for failures that happen after the macro started
/// running (so any MsgBox shown before the failure isn't silently lost),
/// and `&[]` for failures that happen before that (nothing could have
/// fired yet).
fn fail_json(err: ElixceeError, messages: &[String]) -> ! {
    println!("{}", err.to_json(messages));
    process::exit(1);
}

fn col_to_letters(mut col: u32) -> String {
    let mut bytes = Vec::new();
    while col > 0 {
        col -= 1;
        bytes.push(b'A' + (col % 26) as u8);
        col /= 26;
    }
    bytes.reverse();
    String::from_utf8(bytes).unwrap()
}

fn source_bundle_hash(modules: &[LoadedModule]) -> String {
    // Stable, dependency-free identity for the exact source bundle supplied
    // to this CLI. This is an execution-trace identity, not a cryptographic
    // integrity claim; callers needing provenance should record the files'
    // cryptographic digest alongside the trace.
    let mut hash = 0xcbf29ce484222325u64;
    for module in modules {
        for byte in module
            .name
            .bytes()
            .chain([0u8])
            .chain(module.source.bytes())
        {
            hash ^= u64::from(byte);
            hash = hash.wrapping_mul(0x100000001b3);
        }
    }
    format!("fnv1a64:{hash:016x}")
}

fn trace_events_to_json(events: &[elixcee::vm::TraceEvent]) -> String {
    let values = events
        .iter()
        .map(|event| {
            let span = event
                .span
                .map(|span| format!("{{\"start\":{},\"end\":{}}}", span.start, span.end))
                .unwrap_or_else(|| "null".to_string());
            format!(
                "{{\"sequence\":{},\"execution_id\":{},\"source_hash\":{},\"kind\":{},\"procedure\":{},\"span\":{},\"detail\":{}}}",
                event.sequence,
                diagnostics::json_string(&event.execution_id),
                diagnostics::json_string(&event.source_hash),
                diagnostics::json_string(&event.kind),
                event
                    .procedure
                    .as_deref()
                    .map(diagnostics::json_string)
                    .unwrap_or_else(|| "null".to_string()),
                span,
                diagnostics::json_string(&event.detail),
            )
        })
        .collect::<Vec<_>>()
        .join(",");
    format!("[{values}]")
}

fn format_variant(v: &Variant) -> String {
    match v {
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => f.to_string(),
        Variant::Currency(_) => v.to_string(),
        Variant::Str(s) => s.clone().into(),
        Variant::Boolean(b) => {
            if *b {
                "TRUE".into()
            } else {
                "FALSE".into()
            }
        }
        Variant::Date(s) => serial_to_display(*s),
        Variant::Error(e) => e.as_str().to_string(),
        // Null has no representable cell text, same as Empty — the
        // Empty-vs-Null distinction is a VBA-language one (`IsNull`,
        // `TypeName`), not a CSV/table-output one.
        Variant::Empty | Variant::Null => String::new(),
        Variant::Array(_) | Variant::VbaArray(_) => "[array]".into(),
        Variant::Record(_) => "[record]".into(),
    }
}

/// Build the `"cells"` JSON array from the active sheet's non-empty cells —
/// same selection the plain-text TSV output uses.
fn cells_to_json(vm: &Vm) -> String {
    let mut cells: Vec<_> = vm
        .cells()
        .iter()
        .filter(|(_, c)| !matches!(c.value, Variant::Empty | Variant::Null))
        .collect();
    cells.sort_by_key(|&(&(r, c), _)| (r, c));

    let sheet = diagnostics::json_string(&vm.active_sheet);
    let items: Vec<String> = cells
        .iter()
        .map(|&(&(row, col), content)| {
            let address = diagnostics::json_string(&format!("{}{}", col_to_letters(col), row));
            format!(
                "{{\"sheet\":{},\"address\":{},\"value\":{}}}",
                sheet,
                address,
                diagnostics::variant_to_json(&content.value),
            )
        })
        .collect();
    format!("[{}]", items.join(","))
}

/// Location of a skipped statement. Spans carry no module id, so a
/// multi-module run reports none (same rule as runtime errors).
fn skipped_location(
    span: Option<elixcee::parser::SourceSpan>,
    modules: &[LoadedModule],
) -> Option<diagnostics::SourceLocation> {
    match (span, modules) {
        (Some(span), [module]) => Some(diagnostics::locate(&module.source, &module.path, span)),
        _ => None,
    }
}

/// The `"skipped"` JSON array: statements the run reached but elixcee does
/// not model, so they had no effect. Empty means nothing was dropped.
fn skipped_to_json(vm: &Vm, modules: &[LoadedModule]) -> String {
    let mut items: Vec<String> = vm
        .skipped_statements()
        .iter()
        .map(|s| {
            let location = match skipped_location(s.span, modules) {
                Some(loc) => format!(
                    "{{\"file\":{},\"line\":{},\"column\":{}}}",
                    diagnostics::json_string(&loc.file),
                    loc.line,
                    loc.column
                ),
                None => "null".to_string(),
            };
            format!(
                "{{\"code\":\"I1002\",\"reason\":{},\"location\":{},\"count\":{}}}",
                diagnostics::json_string(&s.reason),
                location,
                s.count
            )
        })
        .collect();
    if vm.skipped_overflow() > 0 {
        items.push(format!(
            "{{\"code\":\"I1002\",\"reason\":\"more skipped statements not listed\",\"location\":null,\"count\":{}}}",
            vm.skipped_overflow()
        ));
    }
    format!("[{}]", items.join(","))
}

/// Plain-text mode: warn on stderr about every skipped statement so a
/// partial result is never silent.
fn report_skipped_to_stderr(vm: &Vm, modules: &[LoadedModule]) {
    for s in vm.skipped_statements() {
        let place = match skipped_location(s.span, modules) {
            Some(loc) => format!("{}:{}:{}: ", loc.file, loc.line, loc.column),
            None => String::new(),
        };
        let times = if s.count > 1 {
            format!(" ({} times)", s.count)
        } else {
            String::new()
        };
        eprintln!("warning: {}skipped (I1002): {}{}", place, s.reason, times);
    }
    if vm.skipped_overflow() > 0 {
        eprintln!(
            "warning: {} more skipped statements not listed",
            vm.skipped_overflow()
        );
    }
}

fn messages_to_json(messages: &[String]) -> String {
    let items: Vec<String> = messages
        .iter()
        .map(|m| diagnostics::json_string(m))
        .collect();
    format!("[{}]", items.join(","))
}

fn main() {
    let args: Vec<String> = env::args().collect();
    install_cli_signal_handlers();
    if env::var_os("ELIXCEE_TEST_SIGNAL_READY").is_some() {
        eprintln!("ELIXCEE_SIGNAL_READY");
    }

    if matches!(
        args.get(1).map(String::as_str),
        Some("--version") | Some("-V")
    ) {
        println!("elixcee {}", env!("CARGO_PKG_VERSION"));
        process::exit(0);
    }
    if args.get(1).map(String::as_str) == Some("check") {
        run_check_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("snapshot") {
        run_snapshot_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("report") {
        run_report_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("audit") {
        run_audit_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("diff") {
        run_diff_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("validate") {
        run_validate_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("repair") {
        run_repair_command(&args[2..]);
    }
    #[cfg(feature = "decrypt")]
    if args.get(1).map(String::as_str) == Some("decrypt") {
        run_decrypt_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("convert") {
        run_convert_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("test-workbook") {
        run_test_workbook_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("diagnose") {
        run_diagnose_command(&args[2..]);
    }
    if args.get(1).map(String::as_str) == Some("diagnose-workbook") {
        run_diagnose_workbook_command(&args[2..]);
    }

    let mut positionals: Vec<String> = Vec::new();
    let mut xlsx_file: Option<String> = None;
    let mut sheet_name: Option<String> = None;
    let mut output: Option<String> = None;
    let mut json = false;
    let mut trace_id: Option<String> = None;
    let mut cancel_file: Option<String> = None;
    let mut debug_assert_policy = DebugAssertPolicy::Ignore;
    let mut external_links = reader::ExternalLinksPolicy::Preserve;
    let mut inputs: Vec<String> = Vec::new();
    let mut fail_on_unsupported = false;
    let mut excel_compat = false;
    let mut host_workbooks: Vec<String> = Vec::new();
    let mut allow_dir: Option<String> = None;
    let mut formula_locale: Option<FormulaLocale> = None;

    let mut i = 1;
    while i < args.len() {
        match args[i].as_str() {
            "--file" => {
                i += 1;
                xlsx_file = args
                    .get(i)
                    .cloned()
                    .or_else(|| die("--file requires a path"));
            }
            "--sheet" => {
                i += 1;
                sheet_name = args
                    .get(i)
                    .cloned()
                    .or_else(|| die("--sheet requires a name"));
            }
            "--output" => {
                i += 1;
                output = args
                    .get(i)
                    .cloned()
                    .or_else(|| die("--output requires a path"));
            }
            "--external-links" => {
                i += 1;
                let value = args
                    .get(i)
                    .unwrap_or_else(|| die("--external-links requires preserve or reject"));
                external_links = parse_external_links_policy(value);
            }
            "--json" => {
                json = true;
            }
            "--trace" => {
                i += 1;
                trace_id = args
                    .get(i)
                    .cloned()
                    .or_else(|| die("--trace requires an execution id"));
            }
            "--cancel-file" => {
                i += 1;
                cancel_file = args
                    .get(i)
                    .cloned()
                    .or_else(|| die("--cancel-file requires a path"));
            }
            "--excel-compat" => excel_compat = true,
            "--debug-assert" => {
                i += 1;
                debug_assert_policy = match args.get(i).map(String::as_str) {
                    Some("ignore") => DebugAssertPolicy::Ignore,
                    Some("error") => DebugAssertPolicy::Error,
                    _ => die("--debug-assert requires ignore or error"),
                };
            }
            "--input" => {
                i += 1;
                inputs.push(
                    args.get(i)
                        .cloned()
                        .unwrap_or_else(|| die("--input requires a value")),
                );
            }
            "--allow-dir" => {
                i += 1;
                allow_dir = Some(
                    args.get(i)
                        .cloned()
                        .unwrap_or_else(|| die("--allow-dir requires a directory")),
                );
            }
            "--formula-locale" => {
                i += 1;
                let value = args
                    .get(i)
                    .unwrap_or_else(|| die("--formula-locale requires en-US or ja-JP"));
                formula_locale = Some(value.parse().unwrap_or_else(|e: String| die(&e)));
            }
            "--fail-on-unsupported" => {
                fail_on_unsupported = true;
            }
            "--workbook" => {
                i += 1;
                host_workbooks.push(
                    args.get(i)
                        .cloned()
                        .unwrap_or_else(|| die("--workbook requires a path")),
                );
            }
            "--help" | "-h" => usage(),
            arg if arg.starts_with('-') => die(&format!("unknown option: {}", arg)),
            _ => positionals.push(args[i].clone()),
        }
        i += 1;
    }

    // Macro name is mandatory in run mode (unlike `check`), so it's always
    // unambiguous: the last positional is the entrypoint, everything before
    // it is a source file. A single file + single macro name — today's only
    // shape until now — parses identically to before.
    if positionals.is_empty() {
        usage();
    }
    let macro_name = positionals.pop().unwrap();
    if positionals.is_empty() {
        usage();
    }
    let vba_paths = positionals;

    let modules = load_modules(&vba_paths, json);

    let mut vm = Vm::new();
    vm.print_msgbox = !json;
    vm.debug_assert_policy = debug_assert_policy;
    vm.fail_on_unsupported = fail_on_unsupported;
    vm.input_box_responses = inputs.into();
    vm.set_formula_locale(formula_locale.unwrap_or_default());
    vm.set_excel_compat(excel_compat);
    if let Some(dir) = allow_dir.as_deref()
        && let Err(err) = vm.allow_dir(dir)
    {
        die(&err);
    }
    if let Some(execution_id) = trace_id.as_deref() {
        vm.enable_trace(execution_id, source_bundle_hash(&modules), 4096);
    }

    let cancellation = Arc::new(AtomicBool::new(false));
    let watcher_stop = Arc::new(AtomicBool::new(false));
    let watcher = start_cli_cancellation_watcher(
        cancel_file,
        Arc::clone(&cancellation),
        watcher_stop.clone(),
    );
    vm.set_cancellation(Some(Arc::clone(&cancellation)));
    let read_options = reader::ReadOptions {
        max_work_units: Some(reader::DEFAULT_READ_MAX_WORK_UNITS),
        timeout_ms: None,
        cancellation: Some(Arc::clone(&cancellation)),
        external_links,
        limits: reader::ReadLimits::default(),
    };

    // Load spreadsheet data if provided
    if let Some(ref path) = xlsx_file {
        // load_workbook_file already sets the active sheet to the first one
        // loaded; only override it if --sheet was explicitly given.
        match vm.load_workbook_file_with_options(path, &read_options) {
            Ok(_) => {}
            Err(e) if e == "workbook has no sheets" => {
                if json {
                    fail_json(ElixceeError::sheet_setup_error(e), &[])
                } else {
                    die(&e)
                }
            }
            Err(e) => {
                if json {
                    fail_json(ElixceeError::io_error(e), &[])
                } else {
                    die(&e)
                }
            }
        }
        if let Some(ref name) = sheet_name
            && let Err(e) = vm.set_active_sheet(name)
        {
            if json {
                fail_json(ElixceeError::sheet_setup_error(e), &[])
            } else {
                die(&e)
            }
        }
    } else if let Some(ref name) = sheet_name
        && let Err(e) = vm.set_active_sheet(name)
    {
        if json {
            fail_json(ElixceeError::sheet_setup_error(e), &[])
        } else {
            die(&e)
        }
    }
    for path in &host_workbooks {
        if let Err(e) = vm.add_host_workbook_file(path) {
            if json {
                fail_json(ElixceeError::io_error(e), &[])
            } else {
                die(&e)
            }
        }
    }
    let start = std::time::Instant::now();
    let run_result = if modules.len() == 1 {
        vm.run_sub(&modules[0].program, &macro_name)
    } else {
        let project: Vec<(String, parser::Program)> = modules
            .iter()
            .map(|m| (m.name.clone(), m.program.clone()))
            .collect();
        vm.run_sub_multi(&project, &macro_name)
    };
    let duration_ms = start.elapsed().as_secs_f64() * 1000.0;
    if let Err(e) = run_result {
        watcher_stop.store(true, Ordering::Relaxed);
        let _ = watcher.join();
        // MsgBox text shown before the failure must still reach the agent —
        // take_messages() before fail_json, not after (fail_json never returns).
        if json {
            // A runtime-error span is a char offset into whichever module's
            // source was executing — but `SourceSpan` carries no module id
            // (deliberately deferred back in Milestone A.5, when there was
            // always exactly one source per run). Reusing it against the
            // wrong module's source would print a confidently wrong
            // location, so multi-module runs report `location: None`
            // instead — single-module runs are completely unaffected and
            // keep today's exact precise location.
            let location = if modules.len() == 1 {
                vm.current_span()
                    .map(|span| diagnostics::locate(&modules[0].source, &modules[0].path, span))
            } else {
                None
            };
            let error = ElixceeError::runtime_error_with_kind(e, vm.take_runtime_failure())
                .with_location(location)
                .with_error_evidence(vm.take_error_evidence())
                .with_trace(vm.take_trace());
            let messages = vm.take_messages();
            fail_json(error, &messages)
        } else {
            die(&format!("runtime error: {}", e))
        }
    }

    // Make the headless file path explicit: a successful VBA mutation is not
    // yet a publishable workbook result until formulas and dynamic-array
    // spills have been recalculated. This also keeps the JSON cell projection
    // and the saved workbook on the same post-calculation state.
    vm.trace_phase("recalculate_start", "workbook");
    if let Err(e) = vm.recalculate_all_with_spills() {
        vm.trace_phase("recalculate_failure", "workbook");
        watcher_stop.store(true, Ordering::Relaxed);
        let _ = watcher.join();
        if json {
            let error = ElixceeError::runtime_error_with_kind(e, vm.take_runtime_failure())
                .with_error_evidence(vm.take_error_evidence())
                .with_trace(vm.take_trace());
            fail_json(error, &vm.take_messages());
        } else {
            die(&format!("recalculation error: {}", e));
        }
    }
    vm.trace_phase("recalculate_end", "workbook");

    watcher_stop.store(true, Ordering::Relaxed);
    let _ = watcher.join();

    if json {
        // Do the (optional) save first so a write failure doesn't leave a
        // success object already printed — --json must emit exactly one
        // JSON object on stdout.
        if let Some(ref path) = output {
            vm.trace_phase("save_start", "workbook");
            if let Err(e) = save_workbook_verified(&vm, path) {
                vm.trace_phase("save_failure", "workbook");
                // The macro already ran successfully — don't drop any MsgBox
                // text it showed just because the save step failed after.
                let error = ElixceeError::io_error(format!("cannot write '{}': {}", path, e))
                    .with_trace(vm.take_trace());
                let messages = vm.take_messages();
                fail_json(error, &messages);
            }
            vm.trace_phase("save_end", "workbook");
        }
        let messages = vm.take_messages();
        let trace = vm.take_trace();
        let trace_field = if trace.is_empty() {
            String::new()
        } else {
            format!(",\"trace\":{}", trace_events_to_json(&trace))
        };
        // Reported only when asked for, so existing output is unchanged.
        let locale_field = formula_locale.map_or_else(String::new, |locale| {
            format!(",\"formula_locale\":\"{}\"", locale.as_str())
        });
        println!(
            "{{\"schema_version\":1,\"ok\":true,\"termination_class\":\"success\",\"entrypoint\":{entrypoint},\"duration_ms\":{duration_ms:.3},\"cells\":{cells},\"messages\":{messages},\"skipped\":{skipped}{trace_field}{locale_field}}}",
            entrypoint = diagnostics::json_string(&macro_name),
            duration_ms = duration_ms,
            cells = cells_to_json(&vm),
            messages = messages_to_json(&messages),
            skipped = skipped_to_json(&vm, &modules),
            trace_field = trace_field,
        );
        return;
    }

    report_skipped_to_stderr(&vm, &modules);

    // Print non-empty cells sorted by (row, col)
    let mut cells: Vec<_> = vm
        .cells()
        .iter()
        .filter(|(_, c)| !matches!(c.value, Variant::Empty | Variant::Null))
        .collect();
    cells.sort_by_key(|&(&(r, c), _)| (r, c));

    for &(&(row, col), content) in &cells {
        println!(
            "{}{}\t{}",
            col_to_letters(col),
            row,
            format_variant(&content.value)
        );
    }

    // Save output file if requested
    if let Some(ref path) = output {
        vm.trace_phase("save_start", "workbook");
        save_workbook_verified(&vm, path)
            .unwrap_or_else(|e| die(&format!("cannot write '{}': {}", path, e)));
        vm.trace_phase("save_end", "workbook");
    }
}
