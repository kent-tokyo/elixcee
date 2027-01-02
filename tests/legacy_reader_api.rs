//! Reading `.xls`, `.xlsb` and `.ods` from memory and from any path, the 1904
//! flag, the code page override and streaming `.xlsb` rows.

use elixcee::reader::rows::{RowReader, RowReaderOptions};
use elixcee::reader::{SheetCell, TypedValueRef, WorkbookReader, read_typed_values, read_workbook};
use std::collections::BTreeMap;

fn fixture(name: &str) -> String {
    format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))
}

const FIXTURES: [&str; 12] = [
    "xlsb/any_sheets.xlsb",
    "xlsb/date.xlsb",
    "xlsb/date_1904.xlsb",
    "xlsb/issues.xlsb",
    "xlsb/merge_cells.xlsb",
    "xlsb/shared_formulas.xlsb",
    "xlsb/sheetjs_short_cells.xlsb",
    "xls/date_1904.xls",
    "xls/issues.xls",
    "xls/xlwt.xls",
    "xls/biff5_write.xls",
    "e2e/source.xlsx",
];

type Cells = BTreeMap<(u32, u32), SheetCell>;

fn cells(sheet: &elixcee::reader::WorkbookSheet) -> Cells {
    sheet.cells.iter().map(|(k, v)| (*k, v.clone())).collect()
}

#[test]
fn bytes_and_odd_paths_read_like_the_named_file() {
    for name in FIXTURES {
        let path = fixture(name);
        let named = read_workbook(&path).unwrap();
        let bytes = std::fs::read(&path).unwrap();
        let odd = std::env::temp_dir().join(format!(
            "elixcee-{}-{}.bin",
            std::process::id(),
            name.replace(['/', '.'], "_")
        ));
        std::fs::write(&odd, &bytes).unwrap();
        let reader = WorkbookReader::new();
        for book in [
            reader.read_bytes(&bytes).unwrap(),
            reader.read_path(&odd).unwrap(),
            reader.read_from(std::io::Cursor::new(&bytes)).unwrap(),
        ] {
            assert_eq!(book.sheets.len(), named.len(), "{name}");
            for (a, b) in book.sheets.iter().zip(&named) {
                assert_eq!(a.name, b.name, "{name}");
                assert_eq!(cells(a), cells(b), "{name} {}", a.name);
            }
        }
        std::fs::remove_file(odd).unwrap();
    }
}

#[cfg(unix)]
#[test]
fn a_non_utf8_file_name_is_read() {
    use std::os::unix::ffi::OsStrExt;
    let name = std::ffi::OsStr::from_bytes(b"\x93\xfa\x96{.xls");
    let path = std::env::temp_dir().join(name);
    // Some file systems refuse such names.
    if std::fs::copy(fixture("xls/issues.xls"), &path).is_ok() {
        assert!(
            !WorkbookReader::new()
                .read_path(&path)
                .unwrap()
                .sheets
                .is_empty()
        );
        std::fs::remove_file(path).unwrap();
    }
}

#[test]
fn the_1904_flag_and_typed_dates() {
    for (name, expected) in [
        ("xlsb/date_1904.xlsb", true),
        ("xls/date_1904.xls", true),
        ("xlsb/date.xlsb", false),
        ("xls/date.xls", false),
    ] {
        let path = fixture(name);
        let bytes = std::fs::read(&path).unwrap();
        assert_eq!(
            WorkbookReader::new().read_bytes(&bytes).unwrap().date1904,
            expected,
            "{name}"
        );
        let values = read_typed_values(&path, None).unwrap();
        assert_eq!(values.date1904(), expected, "{name}");
        let first = values.iter_typed().find_map(|(row, col, v)| match v {
            TypedValueRef::DateTime(when) if (row, col) == (1, 1) => when.date(),
            _ => None,
        });
        assert_eq!(first, Some((2021, 1, 1)), "{name}");
    }
}

#[test]
fn xlsb_rows_match_the_whole_read() {
    for name in FIXTURES.iter().filter(|n| n.starts_with("xlsb/")) {
        let path = fixture(name);
        let book = read_workbook(&path).unwrap();
        let bytes = std::fs::read(&path).unwrap();
        assert_eq!(
            elixcee::reader::rows::sheet_names(&path).unwrap(),
            book.iter().map(|s| s.name.clone()).collect::<Vec<_>>()
        );
        for sheet in &book {
            let rows = RowReader::open_bytes(
                bytes.clone(),
                Some(&sheet.name),
                RowReaderOptions::default(),
            )
            .unwrap();
            let mut streamed = Cells::new();
            for row in rows {
                let row = row.unwrap();
                for (i, cell) in row.cells.into_iter().enumerate() {
                    if let Some(cell) = cell {
                        streamed.insert((row.row, i as u32 + 1), cell);
                    }
                }
            }
            assert_eq!(streamed, cells(sheet), "{name} {}", sheet.name);
        }
    }
}

#[test]
fn xlsb_rows_carry_styles_formulas_and_limits() {
    let path = fixture("xlsb/date_1904.xlsb");
    let mut rows = RowReader::open(&path, None, RowReaderOptions::default()).unwrap();
    assert!(rows.date1904());
    rows.next().unwrap().unwrap();
    assert!(rows.is_date_style(rows.row_meta()[0].style));

    let path = fixture("xlsb/shared_formulas.xlsb");
    let mut rows = RowReader::open(&path, None, RowReaderOptions::default()).unwrap();
    rows.enable_formula_metadata();
    let mut formulas = 0;
    while let Some(row) = rows.next() {
        row.unwrap();
        formulas += rows.row_meta().iter().filter(|m| m.formula).count();
    }
    assert!(formulas > 1000, "{formulas}");

    let limited = RowReader::open(
        &path,
        None,
        RowReaderOptions {
            max_rows: Some(1),
            ..Default::default()
        },
    )
    .unwrap();
    assert_eq!(limited.count(), 1);
    let mut narrow = RowReader::open(
        &path,
        None,
        RowReaderOptions {
            max_row_bytes: 8,
            ..Default::default()
        },
    )
    .unwrap();
    assert!(
        narrow
            .next()
            .unwrap()
            .unwrap_err()
            .contains("max_row_bytes")
    );
}

#[test]
fn cut_xlsb_streams_end_in_errors_not_panics() {
    let bytes = std::fs::read(fixture("xlsb/issues.xlsb")).unwrap();
    for cut in (0..bytes.len()).step_by(97) {
        if let Ok(rows) = RowReader::open_bytes(bytes[..cut].to_vec(), None, Default::default()) {
            rows.for_each(drop);
        }
        let _ = WorkbookReader::new().read_bytes(&bytes[..cut]);
    }
}
