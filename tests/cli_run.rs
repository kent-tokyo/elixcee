//! End-to-end coverage for the headless CLI path: VBA execution, recalculation,
//! JSON projection, and atomic workbook output must describe the same result.

use serde_json::Value;
use std::fs;
use std::process::Command;

#[test]
fn run_recalculates_formula_and_writes_the_requested_workbook() {
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-run-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("main.bas");
    let output_path = directory.join("result.xlsx");
    fs::write(
        &source,
        "Sub Main()\n    Cells(1,1).Value = 10\n    Range(\"B1\").Formula = \"=A1*2\"\nEnd Sub\n",
    )
    .unwrap();

    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "Main",
            "--output",
            output_path.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        output.status.success(),
        "stdout={stdout:?} stderr={stderr:?}"
    );
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    assert_eq!(json["ok"], true);
    assert_eq!(json["termination_class"], "success");
    assert_eq!(json["cells"][0]["address"], "A1");
    assert_eq!(json["cells"][0]["value"], 10);
    assert_eq!(json["cells"][1]["address"], "B1");
    assert_eq!(json["cells"][1]["value"], 20);
    assert!(output_path.is_file(), "CLI did not publish output workbook");

    let mut workbook = calamine::open_workbook::<calamine::Xlsx<_>, _>(&output_path).unwrap();
    let sheet = calamine::Reader::worksheet_range(&mut workbook, "sheet1").unwrap();
    assert_eq!(sheet.get((0, 0)).unwrap().to_string(), "10");
    assert_eq!(sheet.get((0, 1)).unwrap().to_string(), "20");
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn trace_includes_recalculation_and_verified_save_boundaries() {
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-trace-boundary-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("main.bas");
    let output_path = directory.join("result.xlsx");
    fs::write(&source, "Sub Main()\n    Cells(1,1).Value = 10\nEnd Sub\n").unwrap();

    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "Main",
            "--output",
            output_path.to_str().unwrap(),
            "--trace",
            "boundary-test",
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        output.status.success(),
        "stdout={stdout:?} stderr={stderr:?}"
    );
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    let kinds: Vec<_> = json["trace"]
        .as_array()
        .unwrap()
        .iter()
        .filter_map(|event| event["kind"].as_str())
        .collect();
    let position = |kind: &str| kinds.iter().position(|value| *value == kind).unwrap();
    assert!(position("recalculate_start") < position("recalculate_end"));
    assert!(position("recalculate_end") < position("save_start"));
    assert!(position("save_start") < position("save_end"));
    assert!(output_path.is_file());
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn failed_macro_does_not_replace_an_existing_output_workbook() {
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-run-failure-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("failure.bas");
    let output_path = directory.join("result.xlsx");
    fs::write(
        &source,
        "Sub Main()\n    Cells(1,1).Value = 99\n    Err.Raise 5\nEnd Sub\n",
    )
    .unwrap();
    fs::write(&output_path, b"existing output").unwrap();

    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "Main",
            "--output",
            output_path.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        !output.status.success(),
        "stdout={stdout:?} stderr={stderr:?}"
    );
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    assert_eq!(json["ok"], false);
    assert_eq!(json["termination_class"], "runtime_error");
    assert_eq!(json["error"]["kind"], "runtime_error");
    assert_eq!(fs::read(&output_path).unwrap(), b"existing output");
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn save_failure_does_not_replace_an_existing_output_directory() {
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-save-failure-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("main.bas");
    let output_path = directory.join("result.xlsx");
    fs::write(&source, "Sub Main()\n    Cells(1,1).Value = 99\nEnd Sub\n").unwrap();
    fs::create_dir(&output_path).unwrap();
    let sentinel = output_path.join("sentinel");
    fs::write(&sentinel, b"existing directory").unwrap();

    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "Main",
            "--output",
            output_path.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        !output.status.success(),
        "stdout={stdout:?} stderr={stderr:?}"
    );
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    assert_eq!(json["ok"], false);
    assert_eq!(json["error"]["kind"], "io_error");
    assert_eq!(fs::read(&sentinel).unwrap(), b"existing directory");
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn failure_injection_matrix_preserves_outputs_and_next_job_is_clean() {
    const CASES: usize = 100;
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-failure-matrix-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("failure.bas");
    fs::write(
        &source,
        "Sub Main()\n    Cells(1,1).Value = 100\n    Err.Raise 5\nEnd Sub\n",
    )
    .unwrap();

    for case in 0..CASES {
        let output_path = directory.join(format!("result-{case}.xlsx"));
        let sentinel = format!("existing output {case}");
        fs::write(&output_path, sentinel.as_bytes()).unwrap();
        let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
            .args([
                source.to_str().unwrap(),
                "Main",
                "--output",
                output_path.to_str().unwrap(),
                "--json",
            ])
            .output()
            .unwrap();
        let stdout = String::from_utf8(output.stdout).unwrap();
        let stderr = String::from_utf8(output.stderr).unwrap();
        assert!(
            !output.status.success(),
            "case={case} stdout={stdout:?} stderr={stderr:?}"
        );
        let json: Value = serde_json::from_str(stdout.trim()).unwrap();
        assert_eq!(json["ok"], false, "case={case} json={json}");
        assert_eq!(
            json["error"]["kind"], "runtime_error",
            "case={case} json={json}"
        );
        assert_eq!(
            fs::read(&output_path).unwrap(),
            sentinel.as_bytes(),
            "case={case}"
        );
    }

    let success_source = directory.join("success.bas");
    let success_output = directory.join("success.xlsx");
    fs::write(
        &success_source,
        "Sub Main()\n    Cells(1,1).Value = 7\nEnd Sub\n",
    )
    .unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            success_source.to_str().unwrap(),
            "Main",
            "--output",
            success_output.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        output.status.success(),
        "stdout={stdout:?} stderr={stderr:?}"
    );
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    assert_eq!(json["ok"], true);
    assert_eq!(json["cells"][0]["value"], 7);
    assert!(success_output.is_file());
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn preexisting_cancel_file_stops_run_without_publishing_output() {
    const CASES: usize = 100;
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-cancel-matrix-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("main.bas");
    let cancel_file = directory.join("cancel.flag");
    fs::write(&source, "Sub Main()\n    Cells(1,1).Value = 7\nEnd Sub\n").unwrap();
    fs::write(&cancel_file, "cancel").unwrap();

    for case in 0..CASES {
        let output_path = directory.join(format!("result-{case}.xlsx"));
        let sentinel = format!("existing output {case}");
        fs::write(&output_path, sentinel.as_bytes()).unwrap();
        let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
            .args([
                source.to_str().unwrap(),
                "Main",
                "--output",
                output_path.to_str().unwrap(),
                "--cancel-file",
                cancel_file.to_str().unwrap(),
                "--json",
            ])
            .output()
            .unwrap();
        let stdout = String::from_utf8(output.stdout).unwrap();
        let stderr = String::from_utf8(output.stderr).unwrap();
        assert!(
            !output.status.success(),
            "case={case} stdout={stdout:?} stderr={stderr:?}"
        );
        let json: Value = serde_json::from_str(stdout.trim()).unwrap();
        assert_eq!(json["ok"], false, "case={case} json={json}");
        assert!(
            json["error"]["message"]
                .as_str()
                .unwrap_or_default()
                .starts_with("CANCELED:"),
            "case={case} json={json}"
        );
        assert_eq!(
            fs::read(&output_path).unwrap(),
            sentinel.as_bytes(),
            "case={case}"
        );
    }
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn headless_workflow_fixture_runs_against_its_declared_workbook() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
    let source = root.join("compat/vba-workflows/fixtures/Transfer.bas");
    let workbook = root.join("compat/corpus/workbooks/numeric_grid.xlsx");
    let suffix = std::process::id();
    let output_path = std::env::temp_dir().join(format!("elixcee-workflow-{suffix}.xlsx"));

    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "TransferAndRecalculate",
            "--file",
            workbook.to_str().unwrap(),
            "--output",
            output_path.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(
        output.status.success(),
        "stdout={stdout:?} stderr={stderr:?}"
    );
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    let cells = json["cells"].as_array().unwrap();
    let cell_value = |address: &str| {
        cells
            .iter()
            .find(|cell| cell["address"] == address)
            .and_then(|cell| cell["value"].as_i64())
    };
    assert_eq!(cell_value("B2"), Some(30));
    assert_eq!(cell_value("B3"), Some(60));
    assert!(output_path.is_file());
    let _ = fs::remove_file(output_path);
}

/// A two-sheet workbook whose second tab ("Data") has the VBA code name
/// `shData`, written the way Excel stores it (`<sheetPr codeName=...>`).
fn write_code_name_workbook(path: &std::path::Path) {
    use std::io::{Cursor, Write};
    use zip::write::{SimpleFileOptions, ZipWriter};
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    let parts: [(&str, &str); 6] = [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        ),
        (
            "xl/workbook.xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Main" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr codeName="Sheet1"/><sheetData/></worksheet>"#,
        ),
        (
            "xl/worksheets/sheet2.xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr codeName="shData"><tabColor rgb="FF00FF00"/></sheetPr><sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData></worksheet>"#,
        ),
    ];
    for (name, body) in parts {
        zip.start_file(name, options).unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    fs::write(path, zip.finish().unwrap().into_inner()).unwrap();
}

#[test]
fn sheet_code_names_input_box_and_dir_run_from_the_cli() {
    let directory =
        std::env::temp_dir().join(format!("elixcee-cli-codename-{}", std::process::id()));
    let _ = fs::remove_dir_all(&directory);
    fs::create_dir_all(directory.join("files")).unwrap();
    fs::write(directory.join("files").join("in.csv"), "").unwrap();
    let workbook = directory.join("book.xlsx");
    write_code_name_workbook(&workbook);
    let source = directory.join("main.bas");
    fs::write(
        &source,
        "Sub Main()\n\
         \x20   n = shData.Cells(shData.Rows.Count, 1).End(xlUp).Row\n\
         \x20   shData.Cells(n + 1, 1).Value = InputBox(\"Value?\")\n\
         \x20   Sheet1.Range(\"A1\").Value = shData.Name & \"/\" & Sheet1.Name\n\
         \x20   Sheet1.Range(\"A2\").Value = Dir(\"*.csv\")\n\
         \x20   Sheet1.Range(\"A3\").Value = ThisWorkbook.Name & \"|\" & (ThisWorkbook.FullName = ThisWorkbook.Path & Application.PathSeparator & ThisWorkbook.Name)\n\
         End Sub\n",
    )
    .unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "Main",
            "--file",
            workbook.to_str().unwrap(),
            "--sheet",
            "Main",
            "--input",
            "typed",
            "--allow-dir",
            directory.join("files").to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    assert!(output.status.success(), "stdout={stdout:?}");
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    assert_eq!(json["cells"][0]["value"], "Data/Main", "{json}");
    assert_eq!(json["cells"][1]["value"], "in.csv", "{json}");
    assert_eq!(json["cells"][2]["value"], "book.xlsx|True", "{json}");

    // Without --allow-dir, Dir is a blocked external effect.
    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([
            source.to_str().unwrap(),
            "Main",
            "--file",
            workbook.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    assert!(!output.status.success());
    let stdout = String::from_utf8(output.stdout).unwrap();
    assert!(
        stdout.contains("blocked external VBA effect: Dir"),
        "{stdout}"
    );
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn formatting_written_by_a_macro_is_saved_and_read_back_after_reload() {
    let directory = std::env::temp_dir().join(format!("elixcee-cli-format-{}", std::process::id()));
    let _ = fs::remove_dir_all(&directory);
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("main.bas");
    let saved = directory.join("styled.xlsx");
    fs::write(
        &source,
        "Sub Style()\n\
         \x20   Range(\"A1\").Value = \"x\"\n\
         \x20   With Range(\"A1\").Font\n\
         \x20       .Bold = True\n\
         \x20       .Size = 14\n\
         \x20   End With\n\
         \x20   Range(\"A1\").Interior.Color = RGB(255, 255, 0)\n\
         \x20   Columns(\"A\").ColumnWidth = 25\n\
         End Sub\n\
         Sub Check()\n\
         \x20   Range(\"B1\").Value = Range(\"A1\").Font.Bold & \"|\" & Range(\"A1\").Font.Size & \"|\" & Range(\"A1\").Interior.Color & \"|\" & Range(\"A1\").ColumnWidth & \"|\" & Range(\"A2\").Font.Bold\n\
         End Sub\n",
    )
    .unwrap();
    let run = |args: &[&str]| {
        let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
            .args(args)
            .output()
            .unwrap();
        let stdout = String::from_utf8(output.stdout).unwrap();
        assert!(output.status.success(), "stdout={stdout:?}");
        stdout
    };
    run(&[
        source.to_str().unwrap(),
        "Style",
        "--output",
        saved.to_str().unwrap(),
    ]);
    let stdout = run(&[
        source.to_str().unwrap(),
        "Check",
        "--file",
        saved.to_str().unwrap(),
        "--json",
    ]);
    let json: Value = serde_json::from_str(stdout.trim()).unwrap();
    let b1 = json["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|cell| cell["address"] == "B1")
        .unwrap();
    assert_eq!(b1["value"], "True|14|65535|25|False", "{json}");
    let _ = fs::remove_dir_all(directory);
}

#[test]
fn formula_locale_option_applies_to_recalculation_and_is_reported() {
    let suffix = std::process::id();
    let directory = std::env::temp_dir().join(format!("elixcee-cli-locale-{suffix}"));
    fs::create_dir_all(&directory).unwrap();
    let source = directory.join("main.bas");
    fs::write(
        &source,
        "Sub Main()\n    Range(\"A1\").Formula = \"=DOLLAR(3999)\"\nEnd Sub\n",
    )
    .unwrap();
    let run = |extra: &[&str]| {
        let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
            .args([source.to_str().unwrap(), "Main", "--json"])
            .args(extra)
            .output()
            .unwrap();
        serde_json::from_slice::<Value>(&output.stdout).unwrap()
    };
    let default = run(&[]);
    assert_eq!(default["cells"][0]["value"], "$3,999.00");
    assert!(default.get("formula_locale").is_none());
    let japanese = run(&["--formula-locale", "ja-JP"]);
    assert_eq!(japanese["cells"][0]["value"], "¥3,999");
    assert_eq!(japanese["formula_locale"], "ja-JP");
    fs::remove_dir_all(directory).unwrap();
}
