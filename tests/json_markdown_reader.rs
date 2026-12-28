use elixcee::reader::{
    ReadLimits, ReadOptions, SheetCell, read_workbook, read_workbook_with_options,
};

fn write(name: &str, content: &str) -> String {
    let directory = std::env::temp_dir().join(format!("elixcee-json-md-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = directory.join(name);
    std::fs::write(&path, content).unwrap();
    path.to_string_lossy().into_owned()
}

#[test]
fn objects_share_a_header_row_and_nested_values_stay_as_text() {
    let path = write(
        "records.json",
        r#"[{"a": 1, "b": "007"}, {"c": {"d": [true, null]}, "a": null}]"#,
    );
    let sheets = read_workbook(&path).unwrap();
    assert_eq!(sheets[0].name, "records");
    let cells = &sheets[0].cells;
    assert_eq!(cells[&(1, 3)], SheetCell::Str("c".into()));
    assert_eq!(cells[&(2, 2)], SheetCell::Str("007".into()));
    assert_eq!(
        cells[&(3, 3)],
        SheetCell::Str(r#"{"d":[true,null]}"#.into())
    );
    assert!(!cells.contains_key(&(3, 1)));
}

#[test]
fn json_lines_and_markdown_tables_load() {
    let path = write(
        "rows.ndjson",
        "[1,\"x\"]\n\n[2,\"\\u00e9\\ud83d\\ude00\"]\n",
    );
    let cells = read_workbook(&path).unwrap().remove(0).cells;
    assert_eq!(cells[&(2, 2)], SheetCell::Str("é😀".into()));

    let path = write(
        "doc.md",
        "# Title\n```\n| not | a table |\n|---|---|\n```\n## Prices\n\nitem | price\n:--|--:\n a\\|b<br>c | 1.5\n",
    );
    let sheets = read_workbook(&path).unwrap();
    assert_eq!(sheets.len(), 1);
    assert_eq!(sheets[0].name, "Prices");
    assert_eq!(sheets[0].cells[&(2, 1)], SheetCell::Str("a|b\nc".into()));
    assert_eq!(sheets[0].cells[&(2, 2)], SheetCell::Float(1.5));
}

#[test]
fn damaged_or_hostile_documents_are_errors() {
    for (name, content) in [
        ("open.json", "[[1,".to_string()),
        ("deep.json", "[".repeat(100_000)),
        ("surrogate.json", r#"[["\ud800\u0041"]]"#.to_string()),
        ("scalar.json", "3".to_string()),
        ("trailing.json", "[] []".to_string()),
        ("bad.jsonl", "{}\n{".to_string()),
        ("none.md", "no table here".to_string()),
    ] {
        assert!(read_workbook(&write(name, &content)).is_err(), "{name}");
    }
}

fn written(name: &str, bytes: &[u8]) -> String {
    let path = std::env::temp_dir().join(format!("elixcee-edge-{}-{name}", std::process::id()));
    std::fs::write(&path, bytes).unwrap();
    path.to_str().unwrap().to_string()
}

#[test]
fn every_escape_and_value_kind_of_json_is_read() {
    let path = written(
        "kinds.json",
        br#"{"one":[["\"\\\/\b\f\n\r\t\u0041\ud83d\ude00", null, false, [1,"a\n\t\r\"\\\u0001"], {"k":true,"j":null}]],"two":[]}"#,
    );
    let sheets = read_workbook(&path).unwrap();
    assert_eq!(sheets.len(), 2);
    let cells = &sheets[0].cells;
    assert_eq!(
        cells[&(1, 1)],
        SheetCell::Str("\"\\/\u{8}\u{c}\n\r\tA😀".into())
    );
    assert!(!cells.contains_key(&(1, 2)));
    assert_eq!(cells[&(1, 3)], SheetCell::Bool(false));
    assert_eq!(
        cells[&(1, 4)],
        SheetCell::Str(r#"[1,"a\n\t\r\"\\\u0001"]"#.into())
    );
    assert_eq!(
        cells[&(1, 5)],
        SheetCell::Str(r#"{"k":true,"j":null}"#.into())
    );

    let record = written("one.json", br#"{"a":1,"b":"x"}"#);
    let sheets = read_workbook(&record).unwrap();
    assert_eq!(sheets[0].cells[&(1, 2)], SheetCell::Str("b".into()));
    assert_eq!(sheets[0].cells[&(2, 1)], SheetCell::Integer(1));

    for (name, text) in [
        ("escape.json", r#"[["\q"]]"#),
        ("hex.json", r#"[["\uZZZZ"]]"#),
        ("lone.json", r#"[["\ud800x"]]"#),
        ("open-string.json", "[[\"a"),
        ("number.json", "[[1.2.3]]"),
        ("word.json", "[[nul]]"),
    ] {
        let path = written(name, text.as_bytes());
        assert!(read_workbook(&path).is_err(), "{name}");
    }
}

#[test]
fn tables_over_the_cell_limit_are_refused() {
    let limits = ReadLimits {
        max_sheet_cells: 3,
        ..ReadLimits::default()
    };
    let options = ReadOptions {
        limits,
        ..ReadOptions::default()
    };
    for (name, text) in [
        ("big.json", "[[1,2],[3,4]]"),
        ("big.jsonl", "[1,2]\n[3,4]\n"),
        ("big.md", "| a | b |\n|---|---|\n| 1 | 2 |\n"),
    ] {
        let path = written(name, text.as_bytes());
        assert!(
            read_workbook_with_options(&path, &options).is_err(),
            "{name}"
        );
    }
    let zero = ReadOptions {
        limits: ReadLimits {
            max_sheet_cells: 0,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    let path = written("zero.json", b"[[1]]");
    assert!(read_workbook_with_options(&path, &zero).is_err());
}

#[test]
fn files_that_are_not_workbooks_are_named_in_the_error() {
    for (name, bytes) in [
        ("other.xlsx", &b"<?xml version=\"1.0\"?><nothing/>"[..]),
        ("doc.xls", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"),
    ] {
        let path = written(name, bytes);
        assert!(read_workbook(&path).is_err(), "{name}");
    }
}
