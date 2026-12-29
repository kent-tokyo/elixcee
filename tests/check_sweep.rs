//! Static checks over every VBA program embedded in the VM's own unit tests:
//! `check` must analyse each one without panicking, in single-file and
//! project mode, with and without an entry point.
use std::path::Path;

/// Rust string literals starting with `Sub `, `Function `, `Option `,
/// `Dim `, `Private `, `Public ` or `Attribute ` in `path`, unescaped.
fn embedded_vba(path: &Path) -> Vec<String> {
    let text = std::fs::read_to_string(path).unwrap();
    let bytes = text.as_bytes();
    let mut programs = Vec::new();
    let mut i = 0;
    while let Some(offset) = text[i..].find('"') {
        let start = i + offset + 1;
        let rest = &text[start..];
        let looks_like_vba = [
            "Sub ",
            "Function ",
            "Option ",
            "Dim ",
            "Private ",
            "Public ",
            "Attribute ",
        ]
        .iter()
        .any(|prefix| rest.starts_with(prefix));
        // Find the closing quote, honouring escapes.
        let mut j = start;
        let mut out = String::new();
        while j < bytes.len() && bytes[j] != b'"' {
            if bytes[j] == b'\\' && j + 1 < bytes.len() {
                match bytes[j + 1] {
                    b'n' => out.push('\n'),
                    b't' => out.push('\t'),
                    b'r' => out.push('\r'),
                    b'"' => out.push('"'),
                    b'\\' => out.push('\\'),
                    b'\n' => {
                        // Line continuation: skip the newline and indentation.
                        j += 2;
                        while j < bytes.len() && (bytes[j] == b' ' || bytes[j] == b'\t') {
                            j += 1;
                        }
                        continue;
                    }
                    other => {
                        out.push('\\');
                        out.push(other as char);
                    }
                }
                j += 2;
                continue;
            }
            let ch = text[j..].chars().next().unwrap();
            out.push(ch);
            j += ch.len_utf8();
        }
        if looks_like_vba && out.contains("End ") {
            programs.push(out);
        }
        i = j + 1;
        if i >= bytes.len() {
            break;
        }
    }
    programs
}

#[test]
fn check_analyses_every_vba_program_from_the_vm_tests() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let mut programs = Vec::new();
    for dir in [
        "src",
        "src/vm",
        "crates/elixcee-vba/src/vm",
        "crates/elixcee-vba/src/parser",
        "tests",
    ] {
        for entry in std::fs::read_dir(root.join(dir)).unwrap() {
            let path = entry.unwrap().path();
            if path.extension().is_some_and(|ext| ext == "rs") {
                programs.extend(embedded_vba(&path));
            }
        }
    }
    assert!(
        programs.len() > 700,
        "found only {} programs",
        programs.len()
    );
    for (index, source) in programs.iter().enumerate() {
        let entry = source
            .lines()
            .find_map(|line| {
                let line = line.trim_start();
                let line = line
                    .strip_prefix("Public ")
                    .or_else(|| line.strip_prefix("Private "))
                    .unwrap_or(line);
                line.strip_prefix("Sub ")
                    .map(|rest| rest.split('(').next().unwrap_or("").trim().to_string())
            })
            .unwrap_or_default();
        let outcome = std::panic::catch_unwind(|| {
            let _ = elixcee::check::run_check(source, "test.bas", None);
            if !entry.is_empty() {
                let _ = elixcee::check::run_check(source, "test.bas", Some(&entry));
            }
            if let Ok(program) = elixcee::parser::parse(source) {
                let others = std::collections::HashSet::new();
                let _ = elixcee::check::compile_check_errors(&program, &others);
                let _ = elixcee::check::compile_check_errors_strict(&program, &others);
            }
        });
        assert!(
            outcome.is_ok(),
            "check panicked on program #{index}:\n{source}"
        );
    }
}

#[test]
fn every_embedded_vba_program_runs_without_panicking_under_limits() {
    // Debug-build VM frames are large; give deep-but-bounded recursion room.
    std::thread::Builder::new()
        .stack_size(256 * 1024 * 1024)
        .spawn(run_every_embedded_program)
        .unwrap()
        .join()
        .unwrap();
}

fn run_every_embedded_program() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let mut programs = Vec::new();
    for dir in [
        "src",
        "src/vm",
        "crates/elixcee-vba/src/vm",
        "crates/elixcee-vba/src/parser",
        "tests",
    ] {
        for entry in std::fs::read_dir(root.join(dir)).unwrap() {
            let path = entry.unwrap().path();
            if path.extension().is_some_and(|ext| ext == "rs") {
                programs.extend(embedded_vba(&path));
            }
        }
    }
    for (index, source) in programs.iter().enumerate() {
        let Ok(program) = elixcee::parser::parse(source) else {
            continue;
        };
        if std::env::var_os("SWEEP_TRACE").is_some() {
            eprintln!("#{index}");
        }
        let outcome = std::panic::catch_unwind(|| {
            for sub in &program.subs {
                if !sub.params.is_empty() {
                    continue;
                }
                let mut vm = elixcee::vm::Vm::new();
                vm.print_msgbox = false;
                vm.max_instructions = Some(200_000);
                vm.max_call_depth = Some(64);
                vm.deadline = Some(std::time::Instant::now() + std::time::Duration::from_secs(2));
                let _ = vm.run_sub(&program, &sub.name);
            }
        });
        assert!(outcome.is_ok(), "program #{index} panicked:\n{source}");
    }
}

/// Damaged programs: each line of every embedded program is in turn dropped,
/// cut short, or given a stray token. The parser must return a result (an
/// error is fine) and never panic.
#[test]
fn the_parser_survives_damaged_programs() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let mut programs = Vec::new();
    for dir in [
        "src/vm",
        "crates/elixcee-vba/src/vm",
        "crates/elixcee-vba/src/parser",
    ] {
        for entry in std::fs::read_dir(root.join(dir)).unwrap() {
            let path = entry.unwrap().path();
            if path.extension().is_some_and(|ext| ext == "rs") {
                programs.extend(embedded_vba(&path));
            }
        }
    }
    for source in &programs {
        let lines: Vec<&str> = source.lines().collect();
        for index in 0..lines.len() {
            let line = lines[index];
            let half = line
                .char_indices()
                .nth(line.chars().count() / 2)
                .map_or(0, |(i, _)| i);
            for replacement in [
                String::new(),
                line[..half].to_string(),
                format!("{line} )"),
                format!("{line} ,"),
                line.replace('(', ""),
                line.replace(')', ""),
                line.replace('"', ""),
            ] {
                let mut damaged = lines.clone();
                damaged[index] = &replacement;
                let text = damaged.join("\n") + "\n";
                let outcome = std::panic::catch_unwind(|| {
                    if let Ok(program) = elixcee::parser::parse(&text) {
                        let _ = elixcee::check::run_check(&text, "damaged.bas", None);
                        drop(program);
                    }
                });
                assert!(outcome.is_ok(), "parser panicked on:\n{text}");
            }
        }
    }
}
