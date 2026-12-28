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
