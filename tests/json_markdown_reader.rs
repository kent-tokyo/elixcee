use elixcee::reader::{SheetCell, read_workbook};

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
