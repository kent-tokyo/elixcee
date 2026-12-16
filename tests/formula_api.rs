//! Public, runtime-neutral formula API (`elixcee::formula::*`) used by the
//! WASM bridge and other hosts that own a plain workbook map. These tests pin
//! the contract callers rely on: full recalculation, defined-name scoping,
//! structured references, cross-sheet chains and cycle detection.

use std::collections::HashMap;

use elixcee::formula::{
    calculate_workbook, calculate_workbook_with_context, calculate_workbook_with_scoped_names,
    calculate_workbook_with_sheet_order, workbook_has_formula_cycle,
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
fn defined_names_in_japanese_chinese_and_korean() {
    let mut wb = book(vec![(
        "売上",
        vec![
            ((1, 1), value(Variant::Integer(5))),
            ((2, 1), value(Variant::Integer(7))),
            ((1, 2), formula("SUM(金額)")),
            ((2, 2), formula("SUM(금액)*2")),
            ((3, 2), formula("売上!A1+SUM(金额)")),
        ],
    )]);
    let names = HashMap::from([
        ("金額".to_string(), "売上!$A$1:$A$2".to_string()),
        ("금액".to_string(), "売上!$A$1:$A$2".to_string()),
        ("金额".to_string(), "'売上'!$A$1".to_string()),
    ]);
    assert!(calculate_workbook(&mut wb, &names).unwrap());
    assert_eq!(num(&wb["売上"][&(1, 2)].value), 12.0);
    assert_eq!(num(&wb["売上"][&(2, 2)].value), 24.0);
    assert_eq!(num(&wb["売上"][&(3, 2)].value), 10.0);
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

/// Formula grammar that real workbooks use constantly: `^`, postfix `%`,
/// repeated unary signs, scientific notation, error literals, array
/// constants, the `_xlfn.`/`_xlws.`/`_xlpm.` file prefixes, and ranges used
/// as arrays in operators and `IF`.
#[test]
fn excel_operator_and_literal_grammar_evaluates() {
    let cases: &[(&str, Variant)] = &[
        ("=2^3^2", Variant::Integer(64)),
        ("=-2^2", Variant::Integer(4)),
        ("=2*3^2", Variant::Integer(18)),
        ("=10%", Variant::Float(0.1)),
        ("=2^50%", Variant::Float(2f64.sqrt())),
        ("=--A1", Variant::Integer(1)),
        ("=.5+1", Variant::Float(1.5)),
        ("=1E3", Variant::Integer(1000)),
        ("=2.5e-1", Variant::Float(0.25)),
        ("=0^0", Variant::Error(elixcee::types::ExcelError::Num)),
        ("=0^-1", Variant::Error(elixcee::types::ExcelError::DivZero)),
        (
            "=(-8)^(1/3)",
            Variant::Error(elixcee::types::ExcelError::Num),
        ),
        (
            "=\"a\"^2",
            Variant::Error(elixcee::types::ExcelError::Value),
        ),
        ("=IFERROR(#N/A,\"x\")", Variant::Str("x".into())),
        ("=ISERROR(#REF!)", Variant::Boolean(true)),
        (
            "=#DIV/0!",
            Variant::Error(elixcee::types::ExcelError::DivZero),
        ),
        ("=SUM({1,2;3,4})", Variant::Integer(10)),
        ("=INDEX({1,2;3,4},2,1)", Variant::Integer(3)),
        ("=ROWS({1,2;3,4})+COLUMNS({1,2,3})", Variant::Integer(5)),
        ("=MMULT({1,2},{3;4})", Variant::Integer(11)),
        (
            "=VLOOKUP(2,{1,\"a\";2,\"b\"},2,FALSE)",
            Variant::Str("b".into()),
        ),
        (
            "=HLOOKUP(\"b\",{\"a\",\"b\";1,2},2,FALSE)",
            Variant::Integer(2),
        ),
        ("=_xlfn.XLOOKUP(3,A1:A5,A1:A5)", Variant::Integer(3)),
        ("=_xlfn.LET(_xlpm.x,2,_xlpm.x*3)", Variant::Integer(6)),
        ("=SUM(A1:A5*2)", Variant::Integer(30)),
        ("=SUMPRODUCT((A1:A5>2)*A1:A5)", Variant::Integer(12)),
        ("=SUM(A1:A3^2)", Variant::Integer(14)),
        ("=SUM(--(A1:A5>2))", Variant::Integer(3)),
        ("=MAX(IF(A1:A5<4,A1:A5))", Variant::Integer(3)),
    ];
    for (source, expected) in cases {
        let mut cells: Vec<((u32, u32), CellContent)> = (1..=5u32)
            .map(|r| ((r, 1), value(Variant::Integer(r as i64))))
            .collect();
        cells.push(((10, 3), formula(source)));
        let mut wb = book(vec![("Sheet1", cells)]);
        calculate_workbook(&mut wb, &HashMap::new()).unwrap_or_else(|e| panic!("{source}: {e}"));
        assert_eq!(&wb["Sheet1"][&(10, 3)].value, expected, "{source}");
    }
}

/// INDIRECT resolves sheet-qualified text against the workbook (it used to
/// abort the recalculation), unqualified text against the formula's own
/// sheet, and unknown sheets / bad text become `#REF!` in the cell.
#[test]
fn indirect_resolves_sheet_names_and_reports_bad_text_as_ref_error() {
    let cases: &[(&str, Variant)] = &[
        ("=INDIRECT(\"Data!A2\")", Variant::Integer(20)),
        ("=INDIRECT(\"'My Data'!B1\")", Variant::Integer(7)),
        ("=SUM(INDIRECT(\"Data!A1:A3\"))", Variant::Integer(60)),
        ("=INDIRECT(\"A1\")", Variant::Integer(5)),
        ("=INDIRECT(\"Data!R3C1\",FALSE)", Variant::Integer(30)),
        (
            "=INDIRECT(\"Nope!A1\")",
            Variant::Error(elixcee::types::ExcelError::Ref),
        ),
        (
            "=INDIRECT(\"not a ref\")",
            Variant::Error(elixcee::types::ExcelError::Ref),
        ),
    ];
    for (source, expected) in cases {
        let mut wb = book(vec![
            (
                "Data",
                (1..=3u32)
                    .map(|r| ((r, 1), value(Variant::Integer(r as i64 * 10))))
                    .collect(),
            ),
            ("My Data", vec![((1, 2), value(Variant::Integer(7)))]),
            (
                "Sheet1",
                vec![
                    ((1, 1), value(Variant::Integer(5))),
                    ((4, 4), formula(source)),
                ],
            ),
        ]);
        calculate_workbook(&mut wb, &HashMap::new()).unwrap_or_else(|e| panic!("{source}: {e}"));
        assert_eq!(&wb["Sheet1"][&(4, 4)].value, expected, "{source}");
    }
}

/// BYROW/BYCOL over an array constant or computed array call the lambda per
/// row/column instead of once with the whole array.
#[test]
fn byrow_and_bycol_walk_array_constants_line_by_line() {
    let cases: &[(&str, Variant)] = &[
        (
            "=SUM(BYROW({1,2;3,4},LAMBDA(r,MAX(r))))",
            Variant::Integer(6),
        ),
        (
            "=INDEX(BYROW({1,2;3,4},LAMBDA(r,SUM(r))),2)",
            Variant::Integer(7),
        ),
        (
            "=SUM(BYCOL({1,2;3,4},LAMBDA(c,MIN(c))))",
            Variant::Integer(3),
        ),
        (
            "=INDEX(BYCOL(SEQUENCE(2,3),LAMBDA(c,SUM(c))),1,3)",
            Variant::Integer(9),
        ),
    ];
    for (source, expected) in cases {
        let mut wb = book(vec![("Sheet1", vec![((1, 1), formula(source))])]);
        calculate_workbook(&mut wb, &HashMap::new()).unwrap_or_else(|e| panic!("{source}: {e}"));
        assert_eq!(&wb["Sheet1"][&(1, 1)].value, expected, "{source}");
    }
}

/// `A1#` (Excel's ANCHORARRAY) is the array spilled by the formula in A1,
/// also across sheets; `@expr` is implicit intersection (SINGLE).
#[test]
fn spill_references_and_implicit_intersection_evaluate() {
    let cases: &[(&str, Variant)] = &[
        ("=SUM(A1#)", Variant::Integer(6)),
        ("=ROWS(A1#)", Variant::Integer(3)),
        ("=INDEX(A1#,2)", Variant::Integer(2)),
        ("=SUM(A1#*2)", Variant::Integer(12)),
        ("=SUM(Data!B2#)", Variant::Integer(10)),
        ("=COLUMNS(Data!B2#)", Variant::Integer(2)),
        ("=@{5,6}", Variant::Integer(5)),
        ("=@C1:C3+1", Variant::Integer(2)),
        ("=SUM(C1#)", Variant::Error(elixcee::types::ExcelError::Ref)),
    ];
    for (source, expected) in cases {
        let mut wb = book(vec![
            (
                "Sheet1",
                vec![
                    ((1, 1), formula("=SEQUENCE(3)")),
                    ((1, 3), value(Variant::Integer(1))),
                    ((5, 5), formula(source)),
                ],
            ),
            ("Data", vec![((2, 2), formula("={1,2;3,4}"))]),
        ]);
        calculate_workbook(&mut wb, &HashMap::new()).unwrap_or_else(|e| panic!("{source}: {e}"));
        assert_eq!(&wb["Sheet1"][&(5, 5)].value, expected, "{source}");
    }
}

/// Whole-column/row references evaluate over the used part of the sheet
/// (also across sheets), while ROWS/COLUMNS still see the full grid.
#[test]
fn whole_column_and_row_references_evaluate() {
    let cells: Vec<((u32, u32), CellContent)> = (1..=5u32)
        .map(|r| ((r, 1), value(Variant::Integer(r as i64))))
        .chain([
            ((1, 2), value(Variant::Integer(100))),
            ((10, 3), formula("SUM(A:A)")),
            ((11, 3), formula("SUM(1:1)")),
            ((12, 3), formula("COUNTIF(A:A,\">2\")")),
            ((13, 3), formula("VLOOKUP(4,A:B,1,FALSE)")),
            ((14, 3), formula("ROWS(A:A)+COLUMNS(1:1)")),
            ((15, 3), formula("SUM(Sheet2!B:B)")),
        ])
        .collect();
    let mut wb = book(vec![
        ("Sheet1", cells),
        ("Sheet2", vec![((7, 2), value(Variant::Integer(9)))]),
    ]);
    calculate_workbook(&mut wb, &HashMap::new()).unwrap();
    let s = &wb["Sheet1"];
    assert_eq!(s[&(10, 3)].value, Variant::Integer(15));
    assert_eq!(s[&(11, 3)].value, Variant::Integer(101));
    assert_eq!(s[&(12, 3)].value, Variant::Integer(3));
    assert_eq!(s[&(13, 3)].value, Variant::Integer(4));
    assert_eq!(s[&(14, 3)].value, Variant::Integer(1_048_576 + 16_384));
    assert_eq!(s[&(15, 3)].value, Variant::Integer(9));
}

/// One cell whose formula can't use its inputs is `#VALUE!` in that cell,
/// as in Excel -- it must not abort the recalculation of every other cell.
/// Comparison operators order numbers < text < logicals and never fail.
#[test]
fn type_errors_are_cell_values_and_comparisons_use_excel_ordering() {
    use elixcee::types::ExcelError;
    let mut wb = book(vec![
        (
            "Sheet1",
            vec![
                ((1, 1), value(Variant::Str("abc".into()))),
                ((2, 1), formula("A1+1")),
                ((3, 1), formula("-A1")),
                ((4, 1), formula("1/\"x\"")),
                ((5, 1), formula("-\"3\"")),
                ((6, 1), formula("\"a\"<1")),
                ((7, 1), formula("TRUE>\"z\"")),
                ((8, 1), formula("A99<\"a\"")),
                ((9, 1), formula("Sheet2!A1*2")),
            ],
        ),
        ("Sheet2", vec![((1, 1), value(Variant::Integer(21)))]),
    ]);
    calculate_workbook(&mut wb, &HashMap::new()).expect("recalculation must not abort");
    let s = &wb["Sheet1"];
    assert_eq!(s[&(2, 1)].value, Variant::Error(ExcelError::Value));
    assert_eq!(s[&(3, 1)].value, Variant::Error(ExcelError::Value));
    assert_eq!(s[&(4, 1)].value, Variant::Error(ExcelError::Value));
    assert_eq!(s[&(5, 1)].value, Variant::Integer(-3));
    assert_eq!(s[&(6, 1)].value, Variant::Boolean(false));
    assert_eq!(s[&(7, 1)].value, Variant::Boolean(true));
    assert_eq!(s[&(8, 1)].value, Variant::Boolean(true));
    assert_eq!(s[&(9, 1)].value, Variant::Integer(42));
}

/// 3D references (`Sheet1:Sheet3!A1`) aggregate the same cell/range across
/// every sheet in the span; outside an aggregate argument, or with a missing
/// end sheet, they are `#REF!`.
#[test]
fn three_d_references_aggregate_across_the_sheet_span() {
    use elixcee::types::ExcelError;
    let cases: &[(&str, Variant)] = &[
        ("=SUM(S1:S3!A1)", Variant::Integer(6)),
        ("=SUM(S1:S3!A1:A2)", Variant::Integer(66)),
        ("=AVERAGE(S1:S2!A1)", Variant::Float(1.5)),
        ("=MAX('S2:S3'!A2)", Variant::Integer(30)),
        ("=COUNT(S3:S1!A1)", Variant::Integer(3)),
        ("=SUM(S1:Nope!A1)", Variant::Error(ExcelError::Ref)),
        ("=S1:S3!A1+1", Variant::Error(ExcelError::Ref)),
    ];
    for (source, expected) in cases {
        let sheet = |n: i64| {
            vec![
                ((1, 1), value(Variant::Integer(n))),
                ((2, 1), value(Variant::Integer(n * 10))),
            ]
        };
        let mut wb = book(vec![
            ("S1", sheet(1)),
            ("S2", sheet(2)),
            ("S3", sheet(3)),
            ("Total", vec![((1, 1), formula(source))]),
        ]);
        let tabs: Vec<String> = ["S1", "S2", "S3", "Total"].map(String::from).to_vec();
        calculate_workbook_with_sheet_order(
            &mut wb,
            &HashMap::new(),
            &HashMap::new(),
            &HashMap::new(),
            &tabs,
        )
        .unwrap_or_else(|e| panic!("{source}: {e}"));
        assert_eq!(&wb["Total"][&(1, 1)].value, expected, "{source}");
    }
}

/// Excel resolves a 3D span by tab position. With tabs Jan, Feb, Mar, Jun,
/// `Jan:Mar` is Jan+Feb+Mar = 6; sorting names (Feb, Jan, Jun, Mar) would give
/// Jan+Jun+Mar = 8. A plain map has no tab order, so the span is `#REF!` there
/// rather than a silently wrong number.
#[test]
fn three_d_references_follow_tab_order_not_sheet_names() {
    use elixcee::types::ExcelError;
    let months = || {
        book(vec![
            ("Jan", vec![((1, 1), value(Variant::Integer(1)))]),
            ("Feb", vec![((1, 1), value(Variant::Integer(2)))]),
            ("Mar", vec![((1, 1), value(Variant::Integer(3)))]),
            ("Jun", vec![((1, 1), value(Variant::Integer(4)))]),
            (
                "Total",
                vec![
                    ((1, 1), formula("=SUM(Jan:Mar!A1)")),
                    ((2, 1), formula("=SUM(Feb:Feb!A1)")),
                ],
            ),
        ])
    };
    let tabs: Vec<String> = ["Jan", "Feb", "Mar", "Jun", "Total"]
        .map(String::from)
        .to_vec();
    let mut wb = months();
    calculate_workbook_with_sheet_order(
        &mut wb,
        &HashMap::new(),
        &HashMap::new(),
        &HashMap::new(),
        &tabs,
    )
    .unwrap();
    assert_eq!(wb["Total"][&(1, 1)].value, Variant::Integer(6));
    assert_eq!(wb["Total"][&(2, 1)].value, Variant::Integer(2));

    // Inserting a sheet inside the span, or moving one out, changes the result
    // exactly as in Excel.
    let mut wb = months();
    let moved: Vec<String> = ["Jun", "Jan", "Feb", "Mar", "Total"]
        .map(String::from)
        .to_vec();
    calculate_workbook_with_sheet_order(
        &mut wb,
        &HashMap::new(),
        &HashMap::new(),
        &HashMap::new(),
        &moved,
    )
    .unwrap();
    assert_eq!(wb["Total"][&(1, 1)].value, Variant::Integer(6));
    let mut wb = months();
    let inserted: Vec<String> = ["Jan", "Jun", "Feb", "Mar", "Total"]
        .map(String::from)
        .to_vec();
    calculate_workbook_with_sheet_order(
        &mut wb,
        &HashMap::new(),
        &HashMap::new(),
        &HashMap::new(),
        &inserted,
    )
    .unwrap();
    assert_eq!(wb["Total"][&(1, 1)].value, Variant::Integer(10));

    // No tab order: a multi-sheet span is #REF!, a one-sheet span still works.
    let mut wb = months();
    calculate_workbook(&mut wb, &HashMap::new()).unwrap();
    assert_eq!(wb["Total"][&(1, 1)].value, Variant::Error(ExcelError::Ref));
    assert_eq!(wb["Total"][&(2, 1)].value, Variant::Integer(2));
}
