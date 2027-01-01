//! Fixes found by `sweep_tests`, pinned with hand-checked values.
use super::*;
use crate::CellMap;
use crate::formula::parser::parse as fparse;

fn calc(formula: &str) -> Result<Variant, String> {
    evaluate(&fparse(formula)?, &CellMap::new())
}

fn approx(formula: &str, expected: f64) {
    match calc(formula) {
        Ok(Variant::Float(value)) => assert!(
            (value - expected).abs() < 1e-6,
            "{formula}: {value} != {expected}"
        ),
        other => panic!("{formula}: {other:?}"),
    }
}

#[test]
fn coupon_schedules_before_1900_are_num_errors_not_hangs() {
    for formula in [
        "=DURATION(2,3,0,1,1)",
        "=MDURATION(2,3,0,1,1)",
        "=COUPDAYS(2,400,1)",
        "=COUPDAYBS(2,400,1)",
        "=COUPDAYSNC(2,400,1)",
        "=COUPNCD(2,400,1)",
        "=COUPPCD(2,400,1)",
        "=COUPNUM(2,400,1)",
    ] {
        assert_eq!(
            calc(formula),
            Ok(Variant::Error(ExcelError::Num)),
            "{formula}"
        );
    }
    assert_eq!(
        calc("=COUPNCD(DATE(2024,1,25),DATE(2026,11,15),2)"),
        Ok(Variant::Date(45427))
    );
}

#[test]
fn indirect_reads_absolute_addresses() {
    // `ADDRESS` returns these by default, so `INDIRECT(ADDRESS(..))` needs them.
    for address in ["$A$1", "A$1", "$A1", "$A$1:$A$1"] {
        assert_eq!(
            calc(&format!("=ISREF(INDIRECT(\"{address}\"))")),
            Ok(Variant::Boolean(true)),
            "{address}"
        );
    }
}

#[test]
fn indirect_rejects_text_that_is_not_an_address() {
    assert_eq!(
        calc("=INDIRECT(\"<a><b>1</b></a>\")"),
        Ok(Variant::Error(ExcelError::Ref))
    );
    assert_eq!(
        calc("=INDIRECT(\"A$$1\")"),
        Ok(Variant::Error(ExcelError::Ref))
    );
    assert_eq!(
        calc("=INDIRECT(\"ABCD1\")"),
        Ok(Variant::Error(ExcelError::Ref))
    );
}

#[test]
fn replace_appends_past_the_end_and_rejects_bad_positions() {
    assert_eq!(
        calc("=REPLACE(\"abc\",10,1,\"x\")"),
        Ok(Variant::Str("abcx".into()))
    );
    assert_eq!(
        calc("=REPLACE(\"abcdef\",2,3,\"X\")"),
        Ok(Variant::Str("aXef".into()))
    );
    assert_eq!(
        calc("=REPLACE(\"abc\",0,1,\"x\")"),
        Ok(Variant::Error(ExcelError::Value))
    );
    assert_eq!(
        calc("=REPLACE(\"abc\",1,-1,\"x\")"),
        Ok(Variant::Error(ExcelError::Value))
    );
}

#[test]
fn huge_generated_arrays_are_refused_instead_of_allocated() {
    assert!(calc("=SEQUENCE(45000,45100)").is_err());
    assert!(calc("=RANDARRAY(45000,45100)").is_err());
}

#[test]
fn poisson_stays_finite_and_fast_for_large_counts() {
    approx("=POISSON.DIST(2,5,TRUE)", 0.124652019);
    approx("=POISSON.DIST(2,5,FALSE)", 0.084224337);
    approx("=POISSON(0,3,FALSE)", 0.049787068);
    // Normal approximation: Phi((45000.5 - 45100) / sqrt(45100)) ~= 0.3197.
    match calc("=POISSON.DIST(45000,45100,TRUE)") {
        Ok(Variant::Float(value)) => assert!((value - 0.3199).abs() < 1e-3, "{value}"),
        other => panic!("{other:?}"),
    }
}

#[test]
fn percentrank_interpolates_between_values() {
    approx("=PERCENTRANK({1,2,3,4,5},2.5)", 0.375);
    approx("=PERCENTRANK.INC({1,2,3,4,5},2.5,1)", 0.3);
    approx("=PERCENTRANK({1,2,2,3},2)", 0.333);
    approx("=PERCENTRANK({1,2,3,4,5,6,7,8,9,10},4.5)", 0.388);
    approx("=PERCENTRANK({5},5)", 1.0);
    assert_eq!(
        calc("=PERCENTRANK({1,2,3},9)"),
        Ok(Variant::Error(ExcelError::NA))
    );
    assert!(calc("=PERCENTRANK({1,2,3},2,0)").is_err());
}

#[test]
fn text_with_a_date_format_outside_the_date_range_is_a_value_error() {
    for formula in [
        "=TEXT(-1,\"yyyy-mm-dd\")",
        "=TEXT(2958466,\"d\")",
        "=TEXT(1E+21,\"yyyy\")",
        "=TEXT(-0.5,\"h:mm\")",
    ] {
        assert_eq!(
            calc(formula),
            Ok(Variant::Error(ExcelError::Value)),
            "{formula}"
        );
    }
    assert_eq!(
        calc("=TEXT(2958465,\"yyyy-mm-dd\")"),
        Ok(Variant::Str("9999-12-31".into()))
    );
    assert_eq!(calc("=TEXT(-1,\"0.0\")"), Ok(Variant::Str("-1.0".into())));
    // Range.Text-style display keeps a placeholder instead of an error.
    assert_eq!(
        crate::formula::numfmt::format_number(-1.0, "yyyy"),
        "########"
    );
}

#[test]
fn trend_and_growth_default_known_x_and_accept_any_x() {
    // known_x defaults to {1;2;3;...}; GROWTH only needs positive known_y.
    let last = |formula: &str| match calc(formula) {
        Ok(Variant::Array(values)) => as_f64(values.last().unwrap()).unwrap(),
        other => panic!("{formula}: {other:?}"),
    };
    for (formula, expected) in [
        ("=TREND({2;4;8})", 7.666_666_666_666_667),
        ("=TREND({2;4;8},,{4})", 10.666_666_666_666_666),
        ("=GROWTH({2;4;8})", 8.0),
        ("=GROWTH({2;4;8},{0;1;2},{3})", 16.0),
        ("=GROWTH({2;4;8},{-1;0;1},{2})", 16.0),
    ] {
        let value = last(formula);
        assert!((value - expected).abs() < 1e-9, "{formula}: {value}");
    }
    assert!(calc("=GROWTH({2;0;8})").is_err());
}

fn grid() -> CellMap {
    let mut cells = CellMap::new();
    for r in 1..=4u32 {
        for (c, value) in [
            (1, Variant::Integer(r as i64)),
            (2, Variant::Integer(2 * r as i64)),
            (3, Variant::Str(if r % 2 == 1 { "a" } else { "b" }.into())),
        ] {
            cells.insert(
                (r, c),
                CellContent {
                    formula: None,
                    value,
                },
            );
        }
    }
    cells
}

fn on_grid(formula: &str) -> Variant {
    evaluate(&fparse(formula).unwrap(), &grid()).unwrap_or_else(|e| panic!("{formula}: {e}"))
}

#[test]
fn names_bound_to_references_stand_for_the_reference() {
    let ints = |v: &[i64]| Variant::Array(v.iter().map(|&n| Variant::Integer(n)).collect());
    assert_eq!(on_grid("=LET(x,A1:A3,x*2)"), ints(&[2, 4, 6]));
    assert_eq!(on_grid("=LET(x,A1:A3,SUM(x))"), Variant::Integer(6));
    assert_eq!(
        on_grid("=LET(x,A1:B3,ROWS(x)&\"x\"&COLUMNS(x))"),
        Variant::Str("3x2".into())
    );
    assert_eq!(on_grid("=LET(x,A1:A3,y,SUM(x),y+1)"), Variant::Integer(7));
    assert_eq!(on_grid("=LET(x,1,y,x+1,y)"), Variant::Integer(2));
    assert_eq!(on_grid("=LET(x,A2,ROW(x))"), Variant::Integer(2));
    assert_eq!(on_grid("=LET(x,A1:A4,LET(x,2,x))"), Variant::Integer(2));
    assert_eq!(
        on_grid("=LET(x,A1:A4,LAMBDA(x,x+1)(5))"),
        Variant::Integer(6)
    );
    assert_eq!(on_grid("=LAMBDA(x,SUM(x))(A1:A3)"), Variant::Integer(6));
    assert_eq!(
        on_grid("=LAMBDA(x,y,SUM(x)*y)(A1:A3,2)"),
        Variant::Integer(12)
    );
    assert_eq!(
        on_grid("=LAMBDA(x,INDEX(x,2,2))(A1:B3)"),
        Variant::Integer(4)
    );
    assert_eq!(on_grid("=LAMBDA(x,-x)(-A1)"), Variant::Integer(1));
}

#[test]
fn groupby_and_pivotby_show_grand_totals_unless_told_not_to() {
    let s = |t: &str| Variant::Str(t.into());
    let i = Variant::Integer;
    assert_eq!(
        on_grid("=GROUPBY(C1:C4,A1:A4,SUM)"),
        Variant::Array(vec![s("a"), i(4), s("b"), i(6), s("Total"), i(10)].into())
    );
    assert_eq!(
        on_grid("=GROUPBY(C1:C4,A1:A4,SUM,,0)"),
        Variant::Array(vec![s("a"), i(4), s("b"), i(6)].into())
    );
    assert_eq!(
        on_grid("=GROUPBY(C1:C4,A1:A4,SUM,,-1)"),
        Variant::Array(vec![s("Total"), i(10), s("a"), i(4), s("b"), i(6)].into())
    );
    let Variant::Array(pivot) = on_grid("=PIVOTBY(C1:C4,C1:C4,A1:A4,SUM)") else {
        panic!("PIVOTBY did not spill");
    };
    // header row, two groups and a total row, each with a total column
    assert_eq!(pivot.len(), 4 * 4);
    assert_eq!(pivot[pivot.len() - 4], s("Total"));
    assert_eq!(pivot[pivot.len() - 1], i(10));
}

#[test]
fn omitted_dynamic_array_arguments_take_their_defaults() {
    let ints = |v: &[i64]| Variant::Array(v.iter().map(|&n| Variant::Integer(n)).collect());
    assert_eq!(on_grid("=SEQUENCE(,3)"), ints(&[1, 2, 3]));
    assert_eq!(on_grid("=SEQUENCE(2,,5)"), ints(&[5, 6]));
    assert_eq!(on_grid("=SEQUENCE(3,1,,2)"), ints(&[1, 3, 5]));
    assert_eq!(on_grid("=TAKE(A1:B4,,1)"), ints(&[1, 2, 3, 4]));
    assert_eq!(on_grid("=DROP(A1:B4,,-1)"), ints(&[1, 2, 3, 4]));
    assert_eq!(on_grid("=TAKE(A1:B4,1,)"), ints(&[1, 2]));
    let Variant::Array(random) = on_grid("=RANDARRAY(,2,,5)") else {
        panic!("RANDARRAY did not spill");
    };
    assert!(
        random
            .iter()
            .all(|v| matches!(v, Variant::Float(f) if (0.0..=5.0).contains(f)))
    );
}

fn database() -> CellMap {
    let mut cells = CellMap::new();
    let mut put = |r: u32, c: u32, v: Variant| {
        cells.insert(
            (r, c),
            CellContent {
                formula: None,
                value: v,
            },
        );
    };
    let s = |t: &str| Variant::Str(t.into());
    for (c, h) in ["Name", "Qty", "Price"].iter().enumerate() {
        put(1, c as u32 + 1, s(h));
    }
    for (i, (name, qty, price)) in [
        ("apple", 3, 1.5),
        ("banana", 7, 0.25),
        ("cherry", 12, 4.0),
        ("apricot", 5, 2.0),
    ]
    .iter()
    .enumerate()
    {
        let r = i as u32 + 2;
        put(r, 1, s(name));
        put(r, 2, Variant::Integer(*qty));
        put(r, 3, Variant::Float(*price));
    }
    // criteria headers in E1:F1, criteria rows below (rewritten per case)
    put(1, 5, s("Name"));
    put(1, 6, s("Qty"));
    cells
}

#[test]
fn database_and_if_criteria_follow_excels_operators() {
    // (Name criterion, Qty criterion, DSUM of Qty, DCOUNTA)
    let cases: &[(&str, &str, i64, i64)] = &[
        ("a*", "", 8, 2),
        ("ap", "", 8, 2),
        ("", ">=5", 24, 3),
        ("", "<=5", 8, 2),
        ("", "<>7", 20, 3),
        ("", ">5", 19, 2),
        ("", "<5", 3, 1),
        ("", "7", 7, 1),
        ("", "=7", 7, 1),
        ("<>apple", "", 24, 3),
        ("=apple", "", 3, 1),
        ("?pple", "", 3, 1),
        (">b", "", 19, 2),
        ("<b", "", 8, 2),
        ("", ">x", 0, 0),
        ("", "=x", 0, 0),
        ("", "<>", 27, 4),
        ("", "=", 0, 0),
    ];
    for &(name, qty, sum, count) in cases {
        let mut cells = database();
        let s = |t: &str| {
            if t.is_empty() {
                Variant::Empty
            } else {
                Variant::Str(t.into())
            }
        };
        cells.insert(
            (2, 5),
            CellContent {
                formula: None,
                value: s(name),
            },
        );
        cells.insert(
            (2, 6),
            CellContent {
                formula: None,
                value: s(qty),
            },
        );
        let eval = |f: &str| evaluate(&fparse(f).unwrap(), &cells).unwrap();
        assert_eq!(
            eval("=DSUM(A1:C5,\"Qty\",E1:F2)"),
            Variant::Integer(sum),
            "{name:?} {qty:?}"
        );
        assert_eq!(
            eval("=DCOUNTA(A1:C5,1,E1:F2)"),
            Variant::Integer(count),
            "{name:?} {qty:?}"
        );
    }
    let cells = database();
    let eval = |f: &str| evaluate(&fparse(f).unwrap(), &cells).unwrap();
    for (formula, expected) in [
        ("=COUNTIF(A2:A5,\"=apple\")", 1),
        ("=COUNTIF(A2:A5,\">b\")", 2),
        ("=COUNTIF(A2:A5,\"<=banana\")", 3),
        ("=COUNTIF(A2:A5,\"=a*\")", 2),
        ("=COUNTIF(B2:B5,\"=7\")", 1),
        ("=COUNTIF(B2:B5,\">b\")", 0),
        ("=COUNTIF(A2:G5,\"=\")", 16),
        ("=COUNTIFS(A2:A5,\">=b\",B2:B5,\"<10\")", 1),
        ("=SUMIF(A2:A5,\"<b\",B2:B5)", 8),
    ] {
        assert_eq!(eval(formula), Variant::Integer(expected), "{formula}");
    }
}

#[test]
fn approximate_lookups_order_text_like_excel() {
    for (formula, expected) in [
        (
            "=VLOOKUP(\"b\",{\"a\",1;\"c\",2;\"e\",3},2,TRUE)",
            Variant::Integer(1),
        ),
        (
            "=VLOOKUP(\"c\",{\"a\",1;\"c\",2;\"e\",3},2)",
            Variant::Integer(2),
        ),
        (
            "=HLOOKUP(\"d\",{\"a\",\"c\",\"e\";1,2,3},2)",
            Variant::Integer(2),
        ),
        ("=MATCH(\"d\",{\"a\",\"c\",\"e\"})", Variant::Integer(2)),
        ("=MATCH(\"d\",{\"e\",\"c\",\"a\"},-1)", Variant::Integer(1)),
        (
            "=LOOKUP(\"d\",{\"a\",\"c\",\"e\"},{1,2,3})",
            Variant::Integer(2),
        ),
        (
            "=VLOOKUP(2.5,{1,\"x\";2,\"y\";3,\"z\"},2)",
            Variant::Str("y".into()),
        ),
    ] {
        assert_eq!(calc(formula), Ok(expected), "{formula}");
    }
}

fn sales() -> CellMap {
    let mut cells = CellMap::new();
    let rows = [
        ("N", "x", 2023, 10),
        ("N", "y", 2023, 20),
        ("N", "x", 2024, 30),
        ("S", "y", 2023, 40),
        ("S", "x", 2024, 50),
        ("S", "y", 2024, 60),
        ("N", "y", 2024, 70),
        ("S", "x", 2023, 80),
    ];
    for (i, (region, product, year, amount)) in rows.iter().enumerate() {
        let r = i as u32 + 1;
        for (c, value) in [
            (1, Variant::Str(region.to_string().into())),
            (2, Variant::Str(product.to_string().into())),
            (3, Variant::Integer(*year)),
            (4, Variant::Integer(*amount)),
        ] {
            cells.insert(
                (r, c),
                CellContent {
                    formula: None,
                    value,
                },
            );
        }
    }
    cells
}

fn render(value: &Variant) -> String {
    match value {
        Variant::Array(items) => items.iter().map(render).collect::<Vec<_>>().join(","),
        Variant::Str(s) => s.clone().into(),
        Variant::Empty => String::new(),
        Variant::Error(e) => e.to_string(),
        other => vba_to_str_for_tests(other),
    }
}

fn vba_to_str_for_tests(value: &Variant) -> String {
    match value {
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => format!("{f}"),
        Variant::Boolean(b) => b.to_string(),
        other => format!("{other:?}"),
    }
}

#[test]
fn pivotby_and_groupby_layouts() {
    let formulas = [
        "=PIVOTBY(A1:B8,C1:C8,D1:D8,SUM)",
        "=PIVOTBY(A1:B8,C1:C8,D1:D8,SUM,0,2)",
        "=PIVOTBY(A1:B8,C1:C8,D1:D8,SUM,0,-2)",
        "=PIVOTBY(A1:A8,B1:C8,D1:D8,SUM,0,1,,2)",
        "=PIVOTBY(A1:A8,B1:C8,D1:D8,SUM,0,1,,-2)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,HSTACK(SUM,COUNT))",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,VSTACK(SUM,MAX))",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,HSTACK(SUM,COUNT),0,0,,0)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,VSTACK(SUM,MAX),0,1,,1)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,3)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,1,-1)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,1,1,1,-1)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,PERCENTOF)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,1,,1,,A1:A8=\"N\")",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,1,,1,,,2)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,3)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,1.5)",
        "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,0,\"x\")",
        "=PIVOTBY(A1:A8,C1:C7,D1:D8,SUM)",
        "=GROUPBY(A1:B8,D1:D8,SUM,0,2)",
        "=GROUPBY(A1:B8,D1:D8,SUM,0,-2)",
        "=GROUPBY(A1:A8,D1:D8,HSTACK(SUM,AVERAGE))",
        "=GROUPBY(A1:A8,D1:D8,VSTACK(SUM,MIN))",
        "=GROUPBY(A1:A8,C1:D8,SUM,0,1,-1)",
        "=GROUPBY(A1:A8,D1:D8,SUM,0,1,,A1:A8=\"S\")",
        "=GROUPBY(A1:A8,D1:D8,SUM,0,1,,,1)",
        "=GROUPBY(A1:A8,D1:D8,COUNTA)",
        "=GROUPBY(A1:A8,D1:D8,LAMBDA(x,MAX(x)-MIN(x)))",
    ];
    let lines: Vec<String> = formulas
        .iter()
        .map(|formula| {
            let value = evaluate(&fparse(formula).unwrap(), &sales())
                .unwrap_or_else(|e| Variant::Str(format!("ERR {e}").into()));
            format!("{formula} => {}", render(&value))
        })
        .collect();
    let expected: Vec<&str> = include_str!("pivot_layouts_expected.txt").lines().collect();
    assert_eq!(lines, expected);
}

#[test]
fn parser_limits_and_damaged_formulas_are_errors_not_panics() {
    // a main-thread-sized stack: 256 nested parentheses in a debug build
    // need more than the 2 MB a test thread gets
    std::thread::Builder::new()
        .stack_size(16 << 20)
        .spawn(parser_limits_body)
        .unwrap()
        .join()
        .unwrap();
}

fn parser_limits_body() {
    let expect_err = |formula: &str, needle: &str| {
        let err = fparse(formula).expect_err(formula);
        assert!(err.contains(needle), "{formula}: {err}");
    };
    expect_err(&format!("={}1", "-".repeat(300)), "maximum depth");
    expect_err(
        &format!("={}1{}", "(".repeat(300), ")".repeat(300)),
        "depth",
    );
    for op in ["+", "&", "*", "^", "=", "%+"] {
        expect_err(
            &format!("={}", vec!["1"; 100_001].join(op)),
            "too many operands",
        );
    }
    let many = |r: &str| format!("=SUM({})", vec![r; 5000].join(","));
    expect_err(&many("A1"), "too many operands");
    expect_err(&many("A1:B2"), "too many operands");
    assert!(fparse(&format!("=SUM({})", vec!["A1"; 4000].join(","))).is_ok());
    expect_err(
        &format!("={}", "ABS(".repeat(300) + "1" + &")".repeat(300)),
        "depth",
    );
    expect_err("={1,2;3", "array constant");
    expect_err("={1,(2)}", "array constant");
    assert!(matches!(calc("=2>=1"), Ok(Variant::Boolean(true))));
    let formulas = [
        "=SUM(Sheet1!$A$1:$B$2,'My Sheet'!C3,{1,2;3,4},-A:A,1:1)>=IF(A1<>\"x\",1.5E+3,#N/A)",
        "=LET(x,SEQUENCE(3),y,LAMBDA(a,a*2),MAP(x,y))&TEXT(DATE(2020,1,2),\"yyyy\")",
        "=Table1[[#Headers],[Qty]]+INDEX(Table1[Qty],1)%+[Book.xlsx]Sheet1!A1^2",
        "=_xlfn.XLOOKUP(\"a\",A1:A9,B1:B9,,0)*-+-R1C1",
    ];
    for formula in formulas {
        for (cut, _) in formula.char_indices().skip(1) {
            let _ = fparse(&formula[..cut]).map(|expr| evaluate(&expr, &CellMap::new()));
        }
    }
}
#[test]
fn filter_picks_rows_or_columns_of_computed_arrays() {
    let values = |formula: &str| match calc(formula) {
        Ok(Variant::Array(values)) => values,
        other => panic!("{formula}: {other:?}"),
    };
    assert_eq!(
        values("=FILTER(SEQUENCE(4),SEQUENCE(4)>2)"),
        vec![Variant::Integer(3), Variant::Integer(4)]
    );
    assert_eq!(
        values("=FILTER({1,2;3,4},{1,0})"),
        vec![Variant::Integer(1), Variant::Integer(3)]
    );
    assert_eq!(
        values("=FILTER({1,2;3,4},{TRUE;FALSE})"),
        vec![Variant::Integer(1), Variant::Integer(2)]
    );
    assert_eq!(
        values("=FILTER({1,2,3},{1,0,1})"),
        vec![Variant::Integer(1), Variant::Integer(3)]
    );
    assert!(calc("=FILTER({1,2;3,4},{1,0,1})").is_err());
}

/// `sales()` plus column E holding numbers mixed with text, an error, a
/// boolean and an empty string.
fn mixed() -> CellMap {
    let mut cells = sales();
    let column = [
        Variant::Integer(5),
        Variant::Str("t".into()),
        Variant::Error(ExcelError::DivZero),
        Variant::Float(2.5),
        Variant::Boolean(true),
        Variant::Integer(8),
        Variant::Str(String::new().into()),
        Variant::Integer(1),
    ];
    for (i, value) in column.into_iter().enumerate() {
        cells.insert(
            (i as u32 + 1, 5),
            CellContent {
                formula: None,
                value,
            },
        );
    }
    cells
}

#[test]
fn aggregate_and_subtotal_over_mixed_values() {
    let mut formulas = Vec::new();
    for function in 1..=19 {
        for option in 0..=7 {
            let k = match function {
                14 | 15 => ",2",
                16 | 18 => ",0.5",
                17 => ",2.7",
                19 => ",1",
                _ => "",
            };
            formulas.push(format!("=AGGREGATE({function},{option},E1:E8{k})"));
            formulas.push(format!("=AGGREGATE({function},{option},D1:D8{k})"));
        }
    }
    for function in (1..=11).chain(101..=111) {
        formulas.push(format!("=SUBTOTAL({function},D1:D8,E1:E8)"));
        formulas.push(format!("=SUBTOTAL({function},D1:D8)"));
    }
    formulas.extend(
        [
            "=AGGREGATE(14,6,E1:E8)",
            "=AGGREGATE(14,6,E1:E8,9)",
            "=AGGREGATE(16,6,E1:E8,2)",
            "=AGGREGATE(20,0,D1:D8)",
            "=AGGREGATE(1,8,D1:D8)",
            "=AGGREGATE(1,0)",
            "=AGGREGATE(4,0,D1:D8,E1:E8)",
            "=AGGREGATE(7,0,D1)",
            "=AGGREGATE(13,0,D1:D8)",
            "=AGGREGATE(13,0,{1,2,2,3,3})",
            "=MODE.SNGL(D1:D8)",
            "=QUARTILE.INC(D1:D8,2.7)",
            "=AGGREGATE(13,6,{1,2,3})",
            "=SUBTOTAL(12,D1:D8)",
            "=SUBTOTAL(9)",
        ]
        .map(String::from),
    );
    let cells = mixed();
    let got: String = formulas
        .iter()
        .map(|formula| {
            let value = fparse(formula)
                .and_then(|expr| evaluate(&expr, &cells))
                .unwrap_or_else(|e| Variant::Str(format!("ERR {e}").into()));
            format!("{formula} => {}\n", render(&value))
        })
        .collect();
    if std::env::var_os("UPDATE_EXPECT").is_some() {
        std::fs::write("src/formula/eval/aggregate_expected.txt", &got).unwrap();
        return;
    }
    assert_eq!(got, include_str!("aggregate_expected.txt"));
}

#[test]
fn rare_argument_shapes() {
    let mut formulas: Vec<String> = Vec::new();
    for month in [
        "Jan", "February", "mar", "April", "May", "jun", "July", "Aug", "Sept", "October", "nov",
        "December", "Foo",
    ] {
        formulas.push(format!("=DATEVALUE(\"5 {month} 2020\")"));
        formulas.push(format!("=MONTH(\"{month} 5, 2020\")"));
    }
    for code in [
        "BEF", "LUF", "DEM", "ESP", "FRF", "IEP", "ITL", "NLG", "ATS", "PTE", "FIM", "GRD", "SIT",
        "XXX",
    ] {
        formulas.push(format!("=EUROCONVERT(100,\"{code}\",\"EUR\")"));
        formulas.push(format!("=EUROCONVERT(100,\"EUR\",\"{code}\",TRUE,3)"));
    }
    for weekend in (1..=7).chain(11..=17).chain([0, 99]) {
        formulas.push(format!(
            "=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),{weekend})"
        ));
    }
    formulas.push("=WORKDAY.INTL(DATE(2024,1,1),10,\"0000011\")".into());
    formulas.push("=WORKDAY.INTL(DATE(2024,1,1),10,\"1111111\")".into());
    for name in [
        "SINH", "COSH", "TANH", "ASINH", "ACOSH", "ATANH", "SEC", "SECH", "CSC", "CSCH", "COT",
        "COTH", "ACOT", "ACOTH",
    ] {
        for x in ["0", "0.5", "2", "-3", "\"x\"", "1E+308"] {
            formulas.push(format!("={name}({x})"));
        }
        formulas.push(format!("={name}(1,2)"));
    }
    for z in [
        "i", "-i", "+i", "3", "-2.5", "4j", "1+i", "2-3i", "1.5e2+2i", "x", "1+2k", "", "+", "-",
    ] {
        formulas.push(format!("=IMABS(\"{z}\")"));
        formulas.push(format!("=IMREAL(\"{z}\")&\"|\"&IMAGINARY(\"{z}\")"));
    }
    for (xml, xpath) in [
        ("<a><b>1</b><b>2</b></a>", "//b"),
        ("<a><b x=\"7\">1</b></a>", "//b/@x"),
        ("<?xml version=\"1.0\"?><!-- c --><a><b>1</b></a>", "/a/b"),
        ("<a><b>1</c></a>", "//b"),
        ("<a><b>1", "//b"),
        ("<a><b>1</b></a>", "//b/text()"),
        ("<a><b>1</b></a>", ""),
        ("<a><b/></a>tail", "//b"),
        ("<a><b><c>q</c></b></a>", "/a//c"),
        ("<a><b>1</b>", "//z"),
    ] {
        formulas.push(format!(
            "=FILTERXML(\"{}\",\"{xpath}\")",
            xml.replace('"', "\"\"")
        ));
    }
    for function in 1..=11 {
        formulas.push(format!("=SUBTOTAL({function},A1:B8)"));
        formulas.push(format!("=SUBTOTAL({function},D1)"));
    }
    formulas.extend(
        [
            "=CHOOSE({1,2},10,20)",
            "=CHOOSE({1;3},A1:A2,B1:B2,C1:C2)",
            "=CHOOSE({1,9},1,2)",
            "=CHOOSE(SEQUENCE(2),D1:D2,D3:D4)",
            "=XLOOKUP(10,D1:D8,A1:B8)",
            "=XLOOKUP(10,A1:B8,D1:D8)",
            "=LOOKUP(25,D1:D8,A1:A8)",
            "=LOOKUP(25,D1:D8,A1:A2)",
        ]
        .map(String::from),
    );
    let cells = sales();
    let got: String = formulas
        .iter()
        .map(|formula| {
            let value = fparse(formula)
                .and_then(|expr| evaluate(&expr, &cells))
                .unwrap_or_else(|e| Variant::Str(format!("ERR {e}").into()));
            format!("{formula} => {}\n", render(&rounded(value)))
        })
        .collect();
    if std::env::var_os("UPDATE_EXPECT").is_some() {
        std::fs::write("src/formula/eval/rare_arguments_expected.txt", &got).unwrap();
        return;
    }
    assert_eq!(got, include_str!("rare_arguments_expected.txt"));
}

/// Floats rounded to 12 significant digits: the last digits of libm results
/// (ACOSH, ...) differ between platforms.
fn rounded(value: Variant) -> Variant {
    match value {
        Variant::Float(f) if f.is_finite() => {
            Variant::Float(format!("{f:.11e}").parse().unwrap_or(f))
        }
        Variant::Array(items) => Variant::Array(items.into_iter().map(rounded).collect()),
        other => other,
    }
}

#[test]
fn operator_chains_on_a_range_evaluate_each_operand_once() {
    // Found by fuzz_formula_eval (a 34-minute hang): the shape of every
    // operator's left side used to be found by evaluating it again, so each
    // added operator doubled the time. 60 operators finish only if it's linear.
    let chain = format!("=SUM(0+A1:B2{})", "+1".repeat(60));
    assert_eq!(calc(&chain), Ok(Variant::Integer(240)));
    let negated = format!("=SUM(0+{}A1:B2{})", "-(1+".repeat(40), ")".repeat(40));
    assert_eq!(calc(&negated), Ok(Variant::Integer(0)));
    let powers = format!("=SUM(A1:B2+1{})", "^1".repeat(60));
    assert_eq!(calc(&powers), Ok(Variant::Integer(4)));
}

#[test]
fn a_column_times_a_row_keeps_its_grid_shape_in_a_longer_formula() {
    let ints = |values: &[i64]| {
        Ok(Variant::Array(
            values.iter().map(|n| Variant::Integer(*n)).collect(),
        ))
    };
    assert_eq!(calc("=({1;2;3}*{1,10})+1"), ints(&[2, 11, 3, 21, 4, 31]));
    assert_eq!(calc("=-({1;2}*{1,10})*{1;2}"), ints(&[-1, -10, -4, -40]));
    assert_eq!(
        calc("=INDEX(({1;2;3}*{1,10})+1,3,2)"),
        Ok(Variant::Integer(31))
    );
    assert_eq!(
        calc("=({1;2;3}+{1;2})+1"),
        Ok(Variant::Error(ExcelError::Value))
    );
}

#[test]
fn array_valued_arguments() {
    let mut formulas: Vec<String> = Vec::new();
    for array in [
        "{1,2,3}",
        "A1:B8",
        "SEQUENCE(3)",
        "-SEQUENCE(3)",
        "{1,\"a\",TRUE}",
        "{1,#N/A}",
        "D1:D8*2",
        "A1:A3&\"\"",
    ] {
        for name in [
            "SUMSQ",
            "PRODUCT",
            "AVERAGEA",
            "MAXA",
            "MINA",
            "DEVSQ",
            "AVEDEV",
            "GEOMEAN",
            "HARMEAN",
            "MEDIAN",
            "VARA",
            "STDEVPA",
            "GCD",
            "LCM",
            "MULTINOMIAL",
        ] {
            formulas.push(format!("={name}({array})"));
        }
        formulas.push(format!("=PERCENTOF({array},{array})"));
        formulas.push(format!("=SUM(-({array}))"));
        formulas.push(format!("=ROWS(LINEST({array},{array}))"));
        formulas.push(format!("=COLUMNS(LOGEST({array},{array},TRUE,TRUE))"));
        formulas.push(format!("=ROWS(TREND({array},{array},{array}))"));
        formulas.push(format!("=COLUMNS(GROWTH({array},{array},{array}))"));
        formulas.push(format!("=ROWS(POWER({array},2))"));
    }
    let cells = sales();
    let got: String = formulas
        .iter()
        .map(|formula| {
            let value = fparse(formula)
                .and_then(|expr| evaluate(&expr, &cells))
                .unwrap_or_else(|e| Variant::Str(format!("ERR {e}").into()));
            format!("{formula} => {}\n", render(&rounded(value)))
        })
        .collect();
    if std::env::var_os("UPDATE_EXPECT").is_some() {
        std::fs::write("src/formula/eval/array_arguments_expected.txt", &got).unwrap();
        return;
    }
    assert_eq!(got, include_str!("array_arguments_expected.txt"));
}

/// Counting whole weeks at once must agree with walking the days.
#[test]
fn workday_count_matches_a_day_by_day_walk() {
    use super::datetime::{count_workdays, is_weekend_intl};
    let masks = [
        [false, false, false, false, false, true, true],
        [true, false, false, false, false, false, false],
        [false, false, false, false, false, false, false],
    ];
    let holidays: std::collections::HashSet<i64> = [45000, 45001, 45005, 45012, 45100].into();
    for mask in masks {
        for lo in 45000..45010i64 {
            for length in [0, 1, 6, 7, 8, 13, 14, 100] {
                let hi = lo + length;
                let walked = (lo..=hi)
                    .filter(|&d| !is_weekend_intl(d, &mask) && !holidays.contains(&d))
                    .count() as i64;
                assert_eq!(
                    count_workdays(lo, hi, &mask, &holidays),
                    walked,
                    "{lo}..={hi}"
                );
            }
        }
    }
}

/// XMATCH and XLOOKUP build a hash index on the second use of a range; it must
/// find the same first and last positions as a scan.
#[test]
fn indexed_exact_match_agrees_with_a_scan() {
    use crate::vm::CellContent;
    let mut cells = CellMap::new();
    let value = |row: u32| match row % 7 {
        0 => Variant::Str(format!("Name{}", row % 40).into()),
        1 => Variant::Str(format!("{}", row % 30).into()),
        2 => Variant::Integer(i64::from(row % 30)),
        3 => Variant::Float(f64::from(row % 30)),
        4 => Variant::Date(i64::from(row % 30)),
        5 => Variant::Boolean(row.is_multiple_of(2)),
        _ => Variant::Empty,
    };
    for row in 1..=200u32 {
        cells.insert(
            (row, 1),
            CellContent {
                value: value(row),
                formula: None,
            },
        );
    }
    let keys = [
        "\"name3\"",
        "\"NAME39\"",
        "\"7\"",
        "7",
        "29.0",
        "\"nothing\"",
        "999",
    ];
    for key in keys {
        let wanted = evaluate(&fparse(&format!("={key}")).unwrap(), &cells).unwrap();
        let hit = |row: &u32| super::operators::variant_eq(&value(*row), &wanted);
        for (mode, expected) in [
            ("1", (1..=200).find(hit)),
            ("-1", (1..=200).rev().find(hit)),
        ] {
            let formula = fparse(&format!("=XMATCH({key},A1:A200,0,{mode})")).unwrap();
            let expected = expected.map_or(Variant::Error(ExcelError::NA), |row| {
                Variant::Integer(i64::from(row))
            });
            for _ in 0..3 {
                assert_eq!(
                    evaluate(&formula, &cells).unwrap(),
                    expected,
                    "{key} {mode}"
                );
            }
        }
    }
}
