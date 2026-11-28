//! Public, runtime-neutral formula API (`elixcee::formula::*`) used by the
//! WASM bridge and other hosts that own a plain workbook map. These tests pin
//! the contract callers rely on: full recalculation, defined-name scoping,
//! structured references, cross-sheet chains and cycle detection.

use std::collections::HashMap;

use elixcee::formula::{
    calculate_workbook, calculate_workbook_with_context, calculate_workbook_with_scoped_names,
    workbook_has_formula_cycle,
};
use elixcee::types::{CellContent, Variant};

type Sheet = HashMap<(u32, u32), CellContent>;
type SheetSpec<'a> = (&'a str, Vec<((u32, u32), CellContent)>);

fn value(v: Variant) -> CellContent {
    CellContent {
        formula: None,
        value: v,
    }
}

fn formula(f: &str) -> CellContent {
    CellContent {
        formula: Some(f.to_string()),
        value: Variant::Empty,
    }
}

fn num(v: &Variant) -> f64 {
    match v {
        Variant::Integer(i) => *i as f64,
        Variant::Float(f) => *f,
        other => panic!("expected a number, got {other:?}"),
    }
}

fn book(sheets: Vec<SheetSpec<'_>>) -> HashMap<String, Sheet> {
    sheets
        .into_iter()
        .map(|(name, cells)| (name.to_string(), cells.into_iter().collect()))
        .collect()
}

#[test]
fn single_sheet_formulas_are_evaluated() {
    let mut wb = book(vec![(
        "Sheet1",
        vec![
            ((1, 1), value(Variant::Integer(2))),
            ((2, 1), value(Variant::Integer(3))),
            ((3, 1), formula("SUM(A1:A2)*10")),
        ],
    )]);
    assert!(calculate_workbook(&mut wb, &HashMap::new()).unwrap());
    assert_eq!(num(&wb["Sheet1"][&(3, 1)].value), 50.0);
}

#[test]
fn workbook_without_formulas_reports_nothing_calculated() {
    let mut wb = book(vec![("Sheet1", vec![((1, 1), value(Variant::Integer(1)))])]);
    assert!(!calculate_workbook(&mut wb, &HashMap::new()).unwrap());
}

#[test]
fn cross_sheet_chain_is_evaluated_in_dependency_order() {
    // Sheet2!A1 depends on Sheet1!A2 which depends on Sheet1!A1; the result
    // must not depend on HashMap iteration order.
    let mut wb = book(vec![
        (
            "Sheet1",
            vec![
                ((1, 1), value(Variant::Integer(4))),
                ((2, 1), formula("A1*2")),
            ],
        ),
        ("Sheet2", vec![((1, 1), formula("Sheet1!A2+1"))]),
    ]);
    assert!(calculate_workbook(&mut wb, &HashMap::new()).unwrap());
    assert_eq!(num(&wb["Sheet1"][&(2, 1)].value), 8.0);
    assert_eq!(num(&wb["Sheet2"][&(1, 1)].value), 9.0);
}

#[test]
fn global_defined_name_expands_to_its_range() {
    let mut wb = book(vec![(
        "Data",
        vec![
            ((1, 1), value(Variant::Integer(5))),
            ((2, 1), value(Variant::Integer(7))),
            ((1, 2), formula("SUM(Prices)")),
        ],
    )]);
    let names = HashMap::from([("prices".to_string(), "Data!$A$1:$A$2".to_string())]);
    assert!(calculate_workbook(&mut wb, &names).unwrap());
    assert_eq!(num(&wb["Data"][&(1, 2)].value), 12.0);
}

#[test]
fn sheet_scoped_name_wins_over_global_name_on_its_own_sheet() {
    let mut wb = book(vec![
        (
            "A",
            vec![
                ((1, 1), value(Variant::Integer(100))),
                ((2, 1), formula("Rate*1")),
            ],
        ),
        (
            "B",
            vec![
                ((1, 1), value(Variant::Integer(7))),
                ((2, 1), formula("Rate*1")),
            ],
        ),
    ]);
    let global = HashMap::from([("rate".to_string(), "A!$A$1".to_string())]);
    let scoped = HashMap::from([(
        "b".to_string(),
        HashMap::from([("rate".to_string(), "B!$A$1".to_string())]),
    )]);
    assert!(calculate_workbook_with_scoped_names(&mut wb, &global, &scoped).unwrap());
    assert_eq!(
        num(&wb["A"][&(2, 1)].value),
        100.0,
        "sheet A uses the global"
    );
    assert_eq!(num(&wb["B"][&(2, 1)].value), 7.0, "sheet B uses its local");
}

#[test]
fn structured_reference_resolves_through_host_supplied_map() {
    let mut wb = book(vec![(
        "Sheet1",
        vec![
            ((2, 1), value(Variant::Integer(10))),
            ((3, 1), value(Variant::Integer(20))),
            ((5, 1), formula("SUM(Sales[Amount])")),
        ],
    )]);
    let structured = HashMap::from([("Sales[Amount]".to_string(), "Sheet1!$A$2:$A$3".to_string())]);
    assert!(
        calculate_workbook_with_context(&mut wb, &HashMap::new(), &HashMap::new(), &structured)
            .unwrap()
    );
    assert_eq!(num(&wb["Sheet1"][&(5, 1)].value), 30.0);
}

#[test]
fn unparseable_formula_is_an_error_not_a_silent_value() {
    let mut wb = book(vec![("Sheet1", vec![((1, 1), formula("SUM(1,"))])]);
    assert!(calculate_workbook(&mut wb, &HashMap::new()).is_err());
}

#[test]
fn cycle_detection_distinguishes_cyclic_from_acyclic_graphs() {
    let cyclic = book(vec![
        ("Sheet1", vec![((1, 1), formula("Sheet2!A1+1"))]),
        ("Sheet2", vec![((1, 1), formula("Sheet1!A1+1"))]),
    ]);
    assert!(workbook_has_formula_cycle(&cyclic));

    let acyclic = book(vec![
        ("Sheet1", vec![((1, 1), value(Variant::Integer(1)))]),
        ("Sheet2", vec![((1, 1), formula("Sheet1!A1+1"))]),
    ]);
    assert!(!workbook_has_formula_cycle(&acyclic));

    let self_ref = book(vec![("Sheet1", vec![((1, 1), formula("A1+1"))])]);
    assert!(workbook_has_formula_cycle(&self_ref));
}
