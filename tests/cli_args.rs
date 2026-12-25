//! Argument errors and small output variants of every `elixcee` subcommand.

use std::path::PathBuf;
use std::process::{Command, Output};

fn dir() -> PathBuf {
    let dir = std::env::temp_dir().join(format!("elixcee-cli-args-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

fn run(args: &[&str]) -> Output {
    Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args(args)
        .current_dir(dir())
        .output()
        .unwrap()
}

fn text(out: &Output) -> String {
    format!(
        "{}{}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    )
}

#[track_caller]
fn expect(args: &[&str], code: i32, needle: &str) {
    let out = run(args);
    assert_eq!(out.status.code(), Some(code), "{args:?}: {}", text(&out));
    assert!(text(&out).contains(needle), "{args:?}: {}", text(&out));
}

fn write(name: &str, content: &str) {
    std::fs::write(dir().join(name), content).unwrap();
}

#[test]
fn missing_and_unknown_arguments() {
    let cases: &[(&[&str], &str)] = &[
        (&[], "Usage"),
        (&["-h"], "Usage"),
        (&["OnlyMacro"], "Usage"),
        (&["a.bas", "Main", "--file"], "--file requires"),
        (&["a.bas", "Main", "--sheet"], "--sheet requires"),
        (&["a.bas", "Main", "--output"], "--output requires"),
        (
            &["a.bas", "Main", "--external-links"],
            "--external-links requires",
        ),
        (
            &["a.bas", "Main", "--external-links", "x"],
            "preserve, reject",
        ),
        (&["a.bas", "Main", "--trace"], "--trace requires"),
        (
            &["a.bas", "Main", "--cancel-file"],
            "--cancel-file requires",
        ),
        (
            &["a.bas", "Main", "--debug-assert", "x"],
            "--debug-assert requires",
        ),
        (&["a.bas", "Main", "--input"], "--input requires"),
        (&["a.bas", "Main", "--allow-dir"], "--allow-dir requires"),
        (&["a.bas", "Main", "--workbook"], "--workbook requires"),
        (&["a.bas", "Main", "--bogus"], "unknown option"),
        (&["check"], "Usage"),
        (&["check", "a.bas", "--entry"], "--entry requires"),
        (&["check", "--bogus"], "unknown option"),
        (&["convert", "--sheet"], "--sheet requires"),
        (&["convert", "--delimiter"], "--delimiter requires"),
        (&["convert", "--delimiter", "ab"], "one character"),
        (&["convert", "--encoding"], "--encoding requires"),
        (&["convert", "--decimal", "x"], "--decimal takes"),
        (&["convert", "--thousands", "x"], "--thousands takes"),
        (&["convert", "--bogus"], "unknown option"),
        (&["convert", "a"], "input and an output"),
        (&["convert", "a.csv", "b.csv"], "writes .xlsx"),
        (
            &["convert", "a.csv", "b.xlsx", "--sheet", "S"],
            "workbook input only",
        ),
        (&["convert", "a.xlsx", "b.xlsx"], "writes .csv"),
        (&["validate"], "requires a file"),
        (&["validate", "a", "b"], "exactly one"),
        (&["validate", "--bogus"], "unknown option"),
        (&["validate", "missing.xlsx"], "error"),
        (&["validate", "missing.xlsx", "--json"], "\"ok\":false"),
        (&["repair"], "requires a file"),
        (&["repair", "a", "b"], "exactly one"),
        (&["repair", "--bogus"], "unknown option"),
        (&["repair", "a", "--output"], "--output requires"),
        (&["repair", "missing.xlsx"], "error"),
        (
            &["repair", "missing.xlsx", "--json", "--force"],
            "\"ok\":false",
        ),
        (&["snapshot"], "Usage"),
        (&["snapshot", "a", "b"], "exactly one"),
        (&["snapshot", "--bogus"], "unknown option"),
        (&["snapshot", "a", "--max-work-units"], "positive integer"),
        (
            &["snapshot", "a", "--max-work-units", "x"],
            "positive integer",
        ),
        (&["snapshot", "a", "--timeout-ms"], "positive integer"),
        (&["snapshot", "a", "--timeout-ms", "x"], "positive integer"),
        (&["snapshot", "a", "--cancel-file"], "requires a path"),
        (&["snapshot", "a", "--external-links"], "requires preserve"),
        (&["snapshot", "missing.xlsx"], "error"),
        (
            &[
                "snapshot",
                "missing.xlsx",
                "--json",
                "--external-links",
                "drop",
            ],
            "\"ok\":false",
        ),
        (&["diagnose"], "Usage"),
        (&["diagnose", "Main"], "Usage"),
        (&["diagnose", "a.bas", "Main"], "Usage"),
        (&["diagnose", "--file"], "--file requires"),
        (&["diagnose", "--bogus"], "unknown option"),
    ];
    for (args, needle) in cases {
        let out = run(args);
        assert!(!out.status.success(), "{args:?}: {}", text(&out));
        assert!(text(&out).contains(needle), "{args:?}: {}", text(&out));
    }
}

#[test]
fn fixture_commands_reject_bad_input() {
    write("bad.toml", "not a fixture");
    write(
        "empty.toml",
        "workbook = \"a.xlsx\"\nvba_files = []\nentrypoint = \"Main\"\n",
    );
    for command in ["test-workbook", "diagnose-workbook"] {
        expect(&[command], 1, "Usage");
        expect(&[command, "a", "b"], 1, "exactly one");
        expect(&[command, "--bogus"], 1, "unknown option");
        for flag in ["--seed", "--case"] {
            expect(&[command, flag], 1, "requires a number");
            expect(&[command, flag, "x"], 1, "non-negative");
        }
        expect(&[command, "missing.toml"], 1, "cannot read");
        expect(&[command, "missing.toml", "--json"], 1, "cannot read");
        expect(&[command, "bad.toml"], 1, "invalid fixture");
        expect(&[command, "bad.toml", "--json"], 1, "invalid fixture");
        let out = run(&[command, "empty.toml"]);
        assert!(!out.status.success(), "{}", text(&out));
        let out = run(&[command, "empty.toml", "--json"]);
        assert!(!out.status.success(), "{}", text(&out));
    }
    expect(&["diagnose-workbook", "--cases"], 1, "requires a number");
    expect(&["diagnose-workbook", "--cases", "x"], 1, "non-negative");
}

#[test]
fn module_loading_and_check_diagnostics() {
    write("one.bas", "Sub Main()\nEnd Sub\n");
    write(
        "two.bas",
        "Sub Main()\nEnd Sub\nFunction F()\nEnd Function\n",
    );
    write("three.bas", "Function F()\nEnd Function\n");
    write("broken.bas", "Sub (\n");
    std::fs::create_dir_all(dir().join("x")).unwrap();
    write("x/one.bas", "Sub Other()\nEnd Sub\n");
    write(
        "types.bas",
        "Type T\n  a As Long\nEnd Type\nType T\n  b As Long\nEnd Type\nSub Main()\nEnd Sub\n",
    );

    expect(&["missing.bas", "Main"], 1, "error");
    expect(&["missing.bas", "Main", "--json"], 1, "\"ok\":false");
    expect(&["broken.bas", "Main"], 1, "parse error");
    expect(&["broken.bas", "Main", "--json"], 1, "parse_error");
    expect(
        &["one.bas", "x/one.bas", "Main"],
        1,
        "duplicate module name",
    );
    expect(
        &["one.bas", "x/one.bas", "Main", "--json"],
        1,
        "duplicate module name",
    );

    expect(&["check", "one.bas"], 0, "ok");
    expect(&["check", "missing.bas"], 1, "E3001");
    expect(&["check", "broken.bas", "--json"], 1, "E2001");
    expect(&["check", "one.bas", "x/one.bas"], 1, "E1006");
    expect(&["check", "types.bas"], 1, "E1012");
    expect(&["check", "one.bas", "two.bas"], 1, "E1005");
    expect(&["check", "two.bas", "three.bas"], 1, "duplicate Function");
    expect(
        &["check", "one.bas", "three.bas", "--entry", "Nope"],
        1,
        "E1002",
    );
}

#[test]
fn convert_repair_and_validate_round_trip() {
    write("in.csv", "a;b\n1.000,5;x\n");
    expect(
        &[
            "convert",
            "in.csv",
            "out.xlsx",
            "--delimiter",
            "semicolon",
            "--decimal",
            "comma",
            "--thousands",
            "point",
            "--encoding",
            "utf-8",
        ],
        0,
        "row(s)",
    );
    for delimiter in ["tab", "comma", "|"] {
        expect(
            &[
                "convert",
                "out.xlsx",
                "out.txt",
                "--delimiter",
                delimiter,
                "--bom",
            ],
            0,
            "row(s)",
        );
    }
    for thousands in ["space", "comma", "apostrophe", "none"] {
        expect(
            &[
                "convert",
                "out.xlsx",
                "o.csv",
                "--thousands",
                thousands,
                "--decimal",
                "point",
                "--no-convert",
            ],
            0,
            "row(s)",
        );
    }
    expect(&["convert", "missing.csv", "m.xlsx"], 1, "error");

    expect(&["validate", "out.xlsx"], 0, "0 error(s)");
    expect(&["validate", "out.xlsx", "--json"], 0, "\"ok\":true");
    expect(&["repair", "out.xlsx", "--force"], 0, "error(s) before");
    expect(
        &[
            "repair",
            "out.xlsx",
            "-o",
            "fixed.xlsx",
            "--force",
            "--json",
        ],
        0,
        "\"actions\"",
    );
    expect(&["repair", "out.xlsx", "-o", "fixed.xlsx"], 2, "error");

    let mut broken = std::fs::read(dir().join("out.xlsx")).unwrap();
    broken.truncate(broken.len() - 60);
    std::fs::write(dir().join("broken.xlsx"), broken).unwrap();
    for args in [
        &["repair", "broken.xlsx", "--force"][..],
        &["repair", "broken.xlsx", "--force", "--json"],
    ] {
        let out = run(args);
        assert!(out.status.code().is_some(), "{}", text(&out));
    }
    expect(
        &[
            "snapshot",
            "out.xlsx",
            "--external-links",
            "reject",
            "--timeout-ms",
            "5000",
            "--max-work-units",
            "100000",
            "--cancel-file",
            "nope",
        ],
        0,
        "",
    );
}
