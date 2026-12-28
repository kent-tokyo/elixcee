//! Apple Numbers input. See `tests/fixtures/numbers/README.md`.

use elixcee::reader::{SheetCell, read_workbook};

fn fixture() -> String {
    format!(
        "{}/tests/fixtures/numbers/tables.numbers",
        env!("CARGO_MANIFEST_DIR")
    )
}

#[test]
fn reads_tables_values_formats_and_merges() {
    let sheets = read_workbook(&fixture()).unwrap();
    let names: Vec<&str> = sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, ["Data - T1", "Data - T2", "Other"]);

    let first = &sheets[0];
    let text = |at| match first.cells.get(&at) {
        Some(SheetCell::Str(s)) => s.to_string(),
        _ => panic!("expected text at {at:?}"),
    };
    let number = |at| match first.cells.get(&at) {
        Some(SheetCell::Integer(n)) => *n as f64,
        Some(SheetCell::Float(f)) => *f,
        _ => panic!("expected a number at {at:?}"),
    };
    assert_eq!(text((1, 1)), "name");
    assert_eq!(text((2, 1)), "りんご");
    assert_eq!(number((2, 2)), 0.1);
    assert_eq!(number((3, 2)), -1_234_567.5);
    assert!(matches!(
        first.cells.get(&(3, 1)),
        Some(SheetCell::Bool(true))
    ));
    // 2024-03-05 13:30, 2024-03-05 and 26:05.
    assert_eq!(number((2, 3)), 45_356.562_5);
    assert_eq!(number((3, 3)), 45_356.0);
    assert_eq!(number((4, 2)), 1565.0 / 1440.0);
    let format = |at| first.cell_number_formats.get(&at).map(String::as_str);
    assert_eq!(format((2, 3)), Some("yyyy-mm-dd hh:mm:ss"));
    assert_eq!(format((3, 3)), Some("yyyy-mm-dd"));
    assert_eq!(format((4, 2)), Some("[h]:mm:ss"));
    assert_eq!(format((2, 2)), None);
    assert_eq!(first.merged_ranges, vec![((5, 1), (5, 2))]);

    // A row in the second tile.
    assert!(matches!(
        sheets[2].cells.get(&(300, 2)),
        Some(SheetCell::Str(s)) if s == "far"
    ));
}

#[test]
fn damaged_files_give_errors_without_panicking() {
    let bytes = std::fs::read(fixture()).unwrap();
    let directory = std::env::temp_dir().join(format!("elixcee-numbers-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = directory.join("damaged.numbers");
    let path = path.to_str().unwrap();
    for at in (0..bytes.len()).step_by(bytes.len() / 400 + 1) {
        let mut damaged = bytes.clone();
        damaged[at] ^= 0x5A;
        std::fs::write(path, &damaged).unwrap();
        let _ = read_workbook(path);
        std::fs::write(path, &bytes[..at]).unwrap();
        assert!(read_workbook(path).is_err() || at + 1024 > bytes.len());
    }
    let _ = std::fs::remove_dir_all(&directory);
}
