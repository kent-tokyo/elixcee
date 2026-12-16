//! CLI paths the other `cli_*` suites don't reach: `validate`, usage and
//! option errors, and the plain-text value printer for each Variant kind.
use std::fs;
use std::path::PathBuf;
use std::process::{Command, Output};

const SOURCE_XLSX: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/tests/fixtures/e2e/source.xlsx"
);

fn elixcee(args: &[&str]) -> Output {
    Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args(args)
        .output()
        .expect("run elixcee binary")
}

fn text(bytes: &[u8]) -> String {
    String::from_utf8_lossy(bytes).into_owned()
}

fn temp(name: &str, body: &[u8]) -> PathBuf {
    let path = std::env::temp_dir().join(format!("elixcee_cli_misc_{name}"));
    fs::write(&path, body).unwrap();
    path
}

#[test]
fn validate_reports_a_clean_file_in_text_and_json() {
    let out = elixcee(&["validate", SOURCE_XLSX]);
    assert!(out.status.success(), "{}", text(&out.stderr));
    assert!(
        text(&out.stdout).contains("0 error(s)"),
        "{}",
        text(&out.stdout)
    );

    let out = elixcee(&["validate", SOURCE_XLSX, "--json"]);
    assert!(out.status.success());
    let json: serde_json::Value = serde_json::from_slice(&out.stdout).unwrap();
    assert_eq!(json["ok"], true);
}

#[test]
fn validate_reports_findings_and_unreadable_files() {
    // A zip with a workbook but no content types or relationships.
    let mut buffer = std::io::Cursor::new(Vec::new());
    {
        use std::io::Write;
        let mut zip = zip::ZipWriter::new(&mut buffer);
        zip.start_file("xl/workbook.xml", zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(b"<workbook/>").unwrap();
        zip.finish().unwrap();
    }
    let broken = temp("broken.xlsx", &buffer.into_inner());
    let broken = broken.to_str().unwrap();

    let out = elixcee(&["validate", broken]);
    assert_eq!(out.status.code(), Some(1));
    assert!(text(&out.stdout).contains("content-types-missing"));

    let out = elixcee(&["validate", "--json", broken]);
    assert_eq!(out.status.code(), Some(1));
    let json: serde_json::Value = serde_json::from_slice(&out.stdout).unwrap();
    assert_eq!(json["ok"], false);
    assert!(
        json["findings"].as_array().is_some_and(|f| !f.is_empty()),
        "{json}"
    );

    let missing = "/definitely/not/here.xlsx";
    let out = elixcee(&["validate", missing]);
    assert_eq!(out.status.code(), Some(2));
    assert!(text(&out.stderr).contains("error:"));
    let out = elixcee(&["validate", missing, "--json"]);
    assert_eq!(out.status.code(), Some(2));
    assert!(text(&out.stdout).starts_with("{\"ok\":false,\"error\":"));
}

#[test]
fn validate_rejects_bad_arguments() {
    for args in [
        &["validate"][..],
        &["validate", "--nope", SOURCE_XLSX][..],
        &["validate", SOURCE_XLSX, SOURCE_XLSX][..],
    ] {
        let out = elixcee(args);
        assert!(!out.status.success(), "{args:?}");
        assert!(!text(&out.stderr).is_empty(), "{args:?}");
    }
}

#[test]
fn run_mode_rejects_bad_options_with_usage_or_a_message() {
    let vba = temp("noop.bas", b"Sub M()\nEnd Sub\n");
    let vba = vba.to_str().unwrap();
    for (args, needle) in [
        (&["--help"][..], "Usage:"),
        (&[][..], "Usage:"),
        (&["M"][..], "Usage:"),
        (
            &[vba, "M", "--external-links"][..],
            "--external-links requires",
        ),
        (
            &[vba, "M", "--external-links", "bogus"][..],
            "must be preserve, reject, or drop",
        ),
        (
            &[vba, "M", "--debug-assert", "maybe"][..],
            "--debug-assert requires",
        ),
        (&[vba, "M", "--allow-dir", "/definitely/not/here"][..], ""),
        (
            &["snapshot", SOURCE_XLSX, "--timeout-ms"][..],
            "--timeout-ms requires",
        ),
        (
            &["snapshot", SOURCE_XLSX, "--timeout-ms", "x"][..],
            "--timeout-ms requires",
        ),
        (
            &["snapshot", SOURCE_XLSX, "--external-links"][..],
            "--external-links requires",
        ),
        (
            &["snapshot", SOURCE_XLSX, SOURCE_XLSX][..],
            "exactly one file",
        ),
        (
            &["test-workbook", "a.toml", "b.toml"][..],
            "exactly one fixture",
        ),
        (
            &["diagnose-workbook", "a.toml", "b.toml"][..],
            "exactly one fixture",
        ),
        (
            &["diagnose-workbook", "/definitely/not/here.toml"][..],
            "cannot read",
        ),
    ] {
        let out = elixcee(args);
        assert!(!out.status.success(), "{args:?} should fail");
        assert!(
            text(&out.stderr).contains(needle),
            "{args:?}: {}",
            text(&out.stderr)
        );
    }
    let out = elixcee(&[
        vba,
        "M",
        "--debug-assert",
        "error",
        "--external-links",
        "drop",
    ]);
    assert!(out.status.success(), "{}", text(&out.stderr));
}

#[test]
fn diagnose_workbook_reports_unreadable_fixtures_as_json() {
    let bad = temp("bad_fixture.toml", b"this is = = not toml");
    let out = elixcee(&["diagnose-workbook", bad.to_str().unwrap(), "--json"]);
    assert!(!out.status.success());
    assert!(
        text(&out.stdout).contains("invalid fixture"),
        "{}",
        text(&out.stdout)
    );
    let out = elixcee(&["diagnose-workbook", "/definitely/not/here.toml", "--json"]);
    assert!(
        text(&out.stdout).contains("cannot read"),
        "{}",
        text(&out.stdout)
    );
    let out = elixcee(&["diagnose-workbook", bad.to_str().unwrap()]);
    assert!(text(&out.stderr).contains("invalid fixture"));
}

#[test]
fn run_mode_prints_every_value_kind() {
    let vba = temp(
        "kinds.bas",
        b"Sub M()\n    Range(\"A1\").Value = 1.5\n    Range(\"A2\").Value = True\n    Range(\"A3\").Value = False\n    Range(\"A4\").Value = DateSerial(2024, 1, 2)\n    Range(\"A5\").Formula = \"=1/0\"\n    Range(\"A6\").Value = \"text\"\nEnd Sub\n",
    );
    let out = elixcee(&[vba.to_str().unwrap(), "M"]);
    assert!(out.status.success(), "{}", text(&out.stderr));
    let stdout = text(&out.stdout);
    for needle in ["1.5", "TRUE", "FALSE", "#DIV/0!", "text"] {
        assert!(stdout.contains(needle), "{needle} missing from {stdout}");
    }
}

#[test]
fn run_mode_reports_a_missing_sheet_and_workbook() {
    let vba = temp("noop2.bas", b"Sub M()\nEnd Sub\n");
    let vba = vba.to_str().unwrap();
    let out = elixcee(&[vba, "M", "--file", SOURCE_XLSX, "--sheet", "NoSuchSheet"]);
    assert!(!out.status.success());
    let out = elixcee(&[
        vba,
        "M",
        "--file",
        SOURCE_XLSX,
        "--sheet",
        "NoSuchSheet",
        "--json",
    ]);
    assert!(!out.status.success());
    assert!(
        text(&out.stdout).contains("\"ok\":false"),
        "{}",
        text(&out.stdout)
    );
    let out = elixcee(&[vba, "M", "--file", "/definitely/not/here.xlsx", "--json"]);
    assert!(!out.status.success());
    assert!(text(&out.stdout).contains("\"ok\":false"));
    let out = elixcee(&[vba, "M", "--file", "/definitely/not/here.xlsx"]);
    assert!(!out.status.success());
}

#[test]
fn subcommand_errors_and_options() {
    let m1 = temp("dup1.bas", b"Function F()\nEnd Function\n");
    let m2 = temp(
        "dup2.bas",
        b"Function F()\nEnd Function\nSub Main()\nEnd Sub\n",
    );
    let bad = temp("bad.bas", b"Sub (\n");
    let csv = temp("in.csv", b"a,b\n1,2\n");
    let dir = std::env::temp_dir();
    let xlsx = dir.join("elixcee_cli_misc_out.xlsx");
    let back = dir.join("elixcee_cli_misc_back.csv");
    let missing = dir.join("elixcee_cli_misc_missing.xlsx");
    let (m1, m2, bad, csv) = (
        m1.to_str().unwrap(),
        m2.to_str().unwrap(),
        bad.to_str().unwrap(),
        csv.to_str().unwrap(),
    );
    let (xlsx, back, missing) = (
        xlsx.to_str().unwrap(),
        back.to_str().unwrap(),
        missing.to_str().unwrap(),
    );
    let toml = dir.join("elixcee_cli_misc_missing.toml");
    let toml = toml.to_str().unwrap();

    // (arguments, text expected on stdout or stderr, exit success)
    let cases: Vec<(Vec<&str>, &str, bool)> = vec![
        (
            vec!["check", m1, m2],
            "duplicate Function 'f' across modules",
            false,
        ),
        (
            vec!["check", m1, m2, "--entry", "Nope"],
            "Sub 'Nope' not found",
            false,
        ),
        (
            vec!["check", bad, "--json"],
            "\"kind\":\"parse_error\"",
            false,
        ),
        (
            vec!["check", missing, "--json"],
            "\"kind\":\"io_error\"",
            false,
        ),
        (
            vec!["convert", csv, xlsx, "--delimiter", "semicolon"],
            "2 row(s)",
            true,
        ),
        (
            vec!["convert", csv, xlsx, "--delimiter", "tab"],
            "2 row(s)",
            true,
        ),
        (vec!["convert", csv, xlsx], "2 row(s)", true),
        (
            vec!["convert", xlsx, back, "--delimiter", "|"],
            "2 row(s)",
            true,
        ),
        (
            vec!["convert", csv, xlsx, "--delimiter", "ab"],
            "takes one character",
            false,
        ),
        (
            vec!["convert", csv, xlsx, "--delimiter"],
            "requires a value",
            false,
        ),
        (
            vec!["convert", csv, back],
            "writes .xlsx from CSV/TSV input",
            false,
        ),
        (
            vec!["convert", csv, xlsx, "--sheet", "X"],
            "workbook input only",
            false,
        ),
        (
            vec!["convert", xlsx, "out.pdf"],
            "from workbook input",
            false,
        ),
        (
            vec!["diagnose", m2, "Main", "--file", missing, "--json"],
            "\"kind\":\"io_error\"",
            false,
        ),
        (
            vec!["diagnose", m2, "Main", "--file", missing],
            "cannot read",
            false,
        ),
        (
            vec!["diagnose", bad, "Main", "--file", xlsx],
            "parse error in",
            false,
        ),
        (vec!["diagnose", m2, "Main"], "Usage:", false),
        (
            vec!["test-workbook", toml, "--json"],
            "\"kind\":\"io_error\"",
            false,
        ),
        (vec!["test-workbook"], "Usage:", false),
        (vec!["diagnose-workbook", toml], "cannot read", false),
        (
            vec![m2, "Main", "--file", xlsx, "--sheet", "Nope", "--json"],
            "sheet_setup_error",
            false,
        ),
        (
            vec![m2, "Main", "--file", xlsx, "--sheet", "Nope"],
            "Sheet 'Nope' not found",
            false,
        ),
        (
            vec![m2, "Main", "--file", missing, "--json"],
            "\"kind\":\"io_error\"",
            false,
        ),
    ];
    for (args, expected, success) in cases {
        let out = elixcee(&args);
        let all = format!("{}{}", text(&out.stdout), text(&out.stderr));
        assert!(all.contains(expected), "{args:?}: {all}");
        assert_eq!(out.status.success(), success, "{args:?}: {all}");
    }
}
