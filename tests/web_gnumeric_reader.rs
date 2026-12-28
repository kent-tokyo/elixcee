//! MHTML web archives and Gnumeric workbooks. See the fixtures' READMEs.

use elixcee::reader::{SheetCell, read_workbook};

fn fixture(name: &str) -> String {
    format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))
}

fn text(cell: Option<&SheetCell>) -> &str {
    match cell {
        Some(SheetCell::Str(s)) => s,
        _ => panic!("expected text"),
    }
}

#[test]
fn reads_each_sheet_of_a_web_archive() {
    let sheets = read_workbook(&fixture("web/book.mht")).unwrap();
    let names: Vec<&str> = sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["売上", "A & B"]);
    assert_eq!(text(sheets[0].cells.get(&(2, 1))), "りんご");
    assert!(matches!(
        sheets[0].cells.get(&(2, 2)),
        Some(SheetCell::Integer(3))
    ));
    assert_eq!(text(sheets[0].cells.get(&(3, 1))), "merged = cell");
    assert_eq!(sheets[0].merged_ranges, vec![((3, 1), (3, 2))]);
    assert_eq!(
        text(sheets[1].cells.get(&(1, 1))),
        "second sheet with a line long enough that quoted-printable has to break it softly into pieces"
    );
}

#[test]
fn reads_gnumeric_values_formulas_formats_and_merges() {
    let sheets = read_workbook(&fixture("gnumeric/sample.gnumeric")).unwrap();
    let names: Vec<&str> = sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["Data", "Other sheet"]);
    let data = &sheets[0];
    assert_eq!(text(data.cells.get(&(3, 1))), "梨");
    assert!(matches!(
        data.cells.get(&(6, 2)),
        Some(SheetCell::Bool(true))
    ));
    // A shared formula moves with each cell it fills.
    let formula = |at| data.formulas.get(&at).map(String::as_str);
    assert_eq!(formula((2, 4)), Some("B2*C2"));
    assert_eq!(formula((4, 4)), Some("B4*C4"));
    assert_eq!(formula((5, 4)), Some("sum(D2:D4)"));
    assert_eq!(
        data.cell_number_formats.get(&(7, 1)).map(String::as_str),
        Some("yyyy-mm-dd")
    );
    assert_eq!(data.merged_ranges, vec![((8, 1), (8, 3))]);
}

#[test]
fn a_loaded_gnumeric_workbook_is_calculated() {
    let mut vm = elixcee::vm::Vm::new();
    vm.load_workbook_file(&fixture("gnumeric/sample.gnumeric"))
        .unwrap();
    assert_eq!(vm.get_cell(5, 4), elixcee::vm::Variant::Float(30.5));
}

#[test]
fn damaged_files_do_not_panic() {
    let directory = std::env::temp_dir().join(format!("elixcee-web-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    for name in ["web/book.mht", "gnumeric/sample.gnumeric"] {
        let bytes = std::fs::read(fixture(name)).unwrap();
        let extension = name.rsplit('.').next().unwrap();
        let path = directory.join(format!("damaged.{extension}"));
        let path = path.to_str().unwrap();
        for at in (0..bytes.len()).step_by(bytes.len() / 200 + 1) {
            let mut damaged = bytes.clone();
            damaged[at] ^= 0x5A;
            std::fs::write(path, &damaged).unwrap();
            let _ = read_workbook(path);
            std::fs::write(path, &bytes[..at]).unwrap();
            let _ = read_workbook(path);
        }
    }
    let _ = std::fs::remove_dir_all(&directory);
}

#[test]
fn gnumeric_cell_types_and_shared_formulas() {
    use std::io::Write;
    let cell = |row: u32, col: u32, attrs: &str, text: &str| {
        format!(r#"<gnm:Cell Row="{row}" Col="{col}" {attrs}>{text}</gnm:Cell>"#)
    };
    let cells = [
        cell(0, 0, r#"ValueType="20""#, "TRUE"),
        cell(0, 1, r#"ValueType="30""#, "3"),
        cell(0, 2, r#"ValueType="40""#, "1.5"),
        cell(0, 3, r#"ValueType="50""#, "#DIV/0!"),
        cell(0, 4, r#"ValueType="50""#, "#nonsense"),
        cell(0, 5, r#"ValueType="60""#, "word"),
        cell(0, 6, r#"ValueType="80""#, "ignored"),
        cell(
            1,
            1,
            r#"ExprID="1""#,
            r#"=$A1+B$1+"C3"&amp;'D 4'!E5+LOG10(F6)"#,
        ),
        cell(3, 2, r#"ExprID="1""#, ""),
        cell(4, 0, "", "plain"),
        cell(0, 0, r#"ValueType="30""#, "not a number"),
    ]
    .concat();
    let xml = format!(
        r#"<?xml version="1.0"?><gnm:Workbook xmlns:gnm="http://www.gnumeric.org/v10.dtd"><gnm:Sheets><gnm:Sheet><gnm:Name>S</gnm:Name><gnm:Cells>{cells}</gnm:Cells></gnm:Sheet></gnm:Sheets></gnm:Workbook>"#
    );
    let path = std::env::temp_dir().join(format!("elixcee-types-{}.gnumeric", std::process::id()));
    std::fs::File::create(&path)
        .unwrap()
        .write_all(xml.as_bytes())
        .unwrap();
    let sheets = read_workbook(path.to_str().unwrap()).unwrap();
    let cells = &sheets[0].cells;
    assert!(matches!(cells.get(&(1, 4)), Some(SheetCell::Error(_))));
    assert!(matches!(cells.get(&(1, 5)), Some(SheetCell::Error(_))));
    assert_eq!(text(cells.get(&(1, 6))), "word");
    assert_eq!(text(cells.get(&(5, 1))), "plain");
    let formula = &sheets[0].formulas[&(4, 3)];
    // Two rows down and one column right; `$` parts, text and names stay.
    assert!(
        formula.starts_with("$A3+C$1+\"C3\"&'D 4'!F7+LOG10(G8)"),
        "{formula}"
    );
    std::fs::remove_file(path).unwrap();
}
