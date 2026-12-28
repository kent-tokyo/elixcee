//! Edge arguments of worksheet functions, one workbook per formula. Each
//! result is pinned in `formulas/edges.txt`; `UPDATE_EXPECT=1` rewrites it.
//!
//! The data: A1:A6 = 1..6, B1:B6 = x y x y x y, C1:C6 = 10..60,
//! D1:D6 = north north south south north south.

use std::collections::HashMap;

use elixcee::formula::calculate_workbook;
use elixcee::types::{CellContent, Variant};

fn evaluate(formula: &str) -> String {
    let mut sheet = elixcee::CellMap::default();
    let mut set = |row: u32, col: u32, value: Variant, formula: Option<String>| {
        sheet.insert((row, col), CellContent { formula, value });
    };
    for row in 1..=6u32 {
        let i = i64::from(row);
        set(row, 1, Variant::Integer(i), None);
        set(
            row,
            2,
            Variant::Str(if row % 2 == 1 { "x" } else { "y" }.into()),
            None,
        );
        set(row, 3, Variant::Integer(i * 10), None);
        let region = if matches!(row, 1 | 2 | 5) {
            "north"
        } else {
            "south"
        };
        set(row, 4, Variant::Str(region.into()), None);
    }
    set(20, 1, Variant::Empty, Some(formula.to_string()));
    let mut book = HashMap::from([("sheet1".to_string(), sheet)]);
    match calculate_workbook(&mut book, &HashMap::new()) {
        Ok(_) => show(&book["sheet1"].get(&(20, 1)).unwrap().value),
        Err(error) => format!("error: {error:?}"),
    }
}

fn show(value: &Variant) -> String {
    match value {
        // Keep the file stable across platforms' last-digit differences.
        Variant::Float(f) => format!("{:.6}", f),
        other => format!("{other:?}"),
    }
}

#[test]
fn edge_arguments() {
    let source = include_str!("formulas/edges.in").replace("\r\n", "\n");
    let got: String = source
        .lines()
        .filter(|line| !line.is_empty())
        .map(|formula| format!("{formula} => {}\n", evaluate(formula)))
        .collect();
    let path = concat!(env!("CARGO_MANIFEST_DIR"), "/tests/formulas/edges.txt");
    if std::env::var_os("UPDATE_EXPECT").is_some() {
        std::fs::write(path, got).unwrap();
        return;
    }
    let want = std::fs::read_to_string(path).unwrap().replace("\r\n", "\n");
    assert_eq!(got, want);
}
