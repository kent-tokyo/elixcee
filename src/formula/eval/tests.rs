use super::*;
use crate::formula::parser::parse as fparse;
use crate::vm::ExcelError;

fn cells_from(pairs: &[((u32, u32), Variant)]) -> CellMap {
    pairs
        .iter()
        .map(|(k, v)| {
            (
                *k,
                CellContent {
                    formula: None,
                    value: v.clone(),
                },
            )
        })
        .collect()
}

#[test]
fn f_dist_density_and_boundaries() {
    let cells = CellMap::new();
    for (formula, expected) in [
        ("=F.DIST(1,2,2,FALSE)", 0.25),
        ("=F.DIST(3,2,2,FALSE)", 0.0625),
        ("=F.DIST(0.25,2,2,FALSE)", 0.64),
        ("=F.DIST(1,1,1,FALSE)", 0.5 / std::f64::consts::PI),
        ("=F.DIST(1,4,2,FALSE)", 8.0 / 27.0),
        ("=F.DIST(3,2,2,TRUE)", 0.75),
        ("=F.DIST(1,2.9,2.9,FALSE)", 0.25),
        ("=F.DIST(0,2,8,FALSE)", 1.0),
        ("=F.DIST(0,4,8,FALSE)", 0.0),
        ("=F.DIST(0,1,8,TRUE)", 0.0),
    ] {
        let result = calc(formula, &cells);
        assert!(
            matches!(result, Variant::Float(v) if (v - expected).abs() < 1e-9),
            "{formula}: expected {expected}, got {result:?}"
        );
    }
    assert_eq!(
        calc("=F.DIST(-1,2,2,FALSE)", &cells),
        Variant::Error(ExcelError::Num)
    );
    assert_eq!(
        calc("=F.DIST(1,0.5,2,TRUE)", &cells),
        Variant::Error(ExcelError::Num)
    );
    assert_eq!(
        calc("=F.DIST(0,1,8,FALSE)", &cells),
        Variant::Error(ExcelError::Num)
    );
}

fn calc(formula: &str, cells: &CellMap) -> Variant {
    evaluate(&fparse(formula).unwrap(), cells).unwrap()
}

#[test]
fn cjk_text_functions() {
    let c = CellMap::new();
    let text = |f: &str| match calc(f, &c) {
        Variant::Str(s) => s,
        other => panic!("{f}: expected text, got {other:?}"),
    };
    assert_eq!(text("=ASC(\"ガッコウ　ＡＢＣ\")"), "ｶﾞｯｺｳ ABC");
    assert_eq!(text("=ASC(\"パーティー。\")"), "ﾊﾟｰﾃｨｰ｡");
    assert_eq!(text("=JIS(\"ｶﾞｯｺｳ ABC\")"), "ガッコウ　ＡＢＣ");
    assert_eq!(text("=DBCS(\"ﾊﾟﾝ\")"), "パン");
    assert_eq!(calc("=LEN(\"𠮷野家\")", &c), Variant::Integer(4));
    assert_eq!(calc("=LENB(\"ｱｲｳ\")", &c), Variant::Integer(3));
    assert_eq!(calc("=LENB(\"あいA\")", &c), Variant::Integer(5));
    assert_eq!(text("=LEFTB(\"ｱあ\",3)"), "ｱあ");
    assert_eq!(calc("=VALUE(\"１２３\")", &c), Variant::Integer(123));
    assert!(
        matches!(calc("=\"１２３\"+1", &c), Variant::Integer(124))
            || calc("=\"１２３\"+1", &c) == Variant::Float(124.0)
    );
    assert_eq!(calc("=NUMBERVALUE(\"１２．５\")", &c), Variant::Float(12.5));
    assert_eq!(text("=CHAR(128)"), "€");
    assert_eq!(text("=CHAR(130)"), "‚");
    assert_eq!(text("=TEXT(45000,\"aaaa\")"), "水曜日");
    assert_eq!(text("=TEXT(1234,\"[DBNum1]G/標準\")"), "千二百三十四");
}

#[test]
fn non_ascii_names_parse_as_names() {
    let c = CellMap::new();
    assert_eq!(calc("=LET(税率,0.1,1000*税率)", &c), Variant::Integer(100));
    assert_eq!(calc("=LET(Tax税率,2,Tax税率*3)", &c), Variant::Integer(6));
    assert_eq!(calc("=LET(세율,5,세율+1)", &c), Variant::Integer(6));
}

#[test]
fn test_arithmetic_ops() {
    let c = CellMap::new();
    assert_eq!(calc("=1+2", &c), Variant::Integer(3));
    assert_eq!(calc("=10-3", &c), Variant::Integer(7));
    assert_eq!(calc("=4*5", &c), Variant::Integer(20));
    assert_eq!(calc("=10/4", &c), Variant::Float(2.5));
    assert_eq!(calc("=(1+2)*3", &c), Variant::Integer(9));
}

#[test]
fn test_engineering_bitwise_and_error_functions() {
    let c = CellMap::new();
    assert_eq!(calc("=BITAND(13,7)", &c), Variant::Integer(5));
    assert_eq!(calc("=BITOR(8,3)", &c), Variant::Integer(11));
    assert_eq!(calc("=BITXOR(15,6)", &c), Variant::Integer(9));
    assert_eq!(calc("=BITLSHIFT(3,2)", &c), Variant::Integer(12));
    assert_eq!(calc("=BITRSHIFT(12,2)", &c), Variant::Integer(3));
    assert_eq!(calc("=BITLSHIFT(8,-2)", &c), Variant::Integer(2));
    assert_eq!(calc("=DELTA(4,4)", &c), Variant::Integer(1));
    assert_eq!(calc("=DELTA(4)", &c), Variant::Integer(0));
    assert_eq!(calc("=GESTEP(5,5)", &c), Variant::Integer(1));
    assert_eq!(calc("=GESTEP(-1)", &c), Variant::Integer(0));
    match calc("=ERF(0)", &c) {
        Variant::Float(value) => assert!(value.abs() < 1e-12),
        other => panic!("ERF: {:?}", other),
    }
    match calc("=ERFC(0)", &c) {
        Variant::Float(value) => assert!((value - 1.0).abs() < 1e-12),
        other => panic!("ERFC: {:?}", other),
    }
    for (formula, expected) in [
        ("=BESSELJ(0,0)", 1.00000000283141),
        ("=BESSELJ(1,0)", 0.765197683755),
        ("=BESSELI(1,0)", 1.266065848034),
        ("=BESSELY(1,0)", 0.088256971398),
        ("=BESSELK(1,0)", 0.421024421083),
        ("=BESSELJ(1.9,2)", 0.3299258286697852),
        ("=BESSELJ(-1.5,1.75)", -0.557936507891),
    ] {
        let value = calc(formula, &c);
        assert!(
            matches!(value, Variant::Float(n) if (n - expected).abs() < 1e-11),
            "{formula}: {value:?}"
        );
    }
    assert_eq!(calc("=BESSELI(0,0)", &c), Variant::Integer(1));
    assert_eq!(calc("=BESSELK(706,0)", &c), Variant::Integer(0));
    for formula in [
        "=BESSELJ(1,-0.5)",
        "=BESSELJ(1E-120,2)",
        "=BESSELI(709.71,0)",
        "=BESSELY(0,0)",
        "=BESSELK(-1,0)",
    ] {
        assert_eq!(
            calc(formula, &c),
            Variant::Error(ExcelError::Num),
            "{formula}"
        );
    }
    assert_eq!(
        calc("=BITLSHIFT(281474976710655,1)", &c),
        Variant::Error(ExcelError::Num)
    );
}

#[test]
fn test_engineering_radix_conversions() {
    let c = CellMap::new();
    assert_eq!(calc("=DEC2BIN(10)", &c), Variant::Str("1010".into()));
    assert_eq!(calc("=DEC2BIN(-1)", &c), Variant::Str("1111111111".into()));
    assert_eq!(calc("=BIN2DEC(\"1111111111\")", &c), Variant::Integer(-1));
    assert_eq!(calc("=DEC2HEX(255)", &c), Variant::Str("FF".into()));
    assert_eq!(calc("=HEX2DEC(\"FF\")", &c), Variant::Integer(255));
    assert_eq!(calc("=BIN2HEX(\"1010\")", &c), Variant::Str("A".into()));
    assert_eq!(calc("=HEX2BIN(\"A\")", &c), Variant::Str("1010".into()));
    assert_eq!(calc("=DEC2OCT(8)", &c), Variant::Str("10".into()));
    assert_eq!(calc("=OCT2DEC(\"10\")", &c), Variant::Integer(8));
    assert_eq!(calc("=BIN2OCT(\"1010\")", &c), Variant::Str("12".into()));
    assert_eq!(calc("=OCT2BIN(\"12\")", &c), Variant::Str("1010".into()));
    assert_eq!(calc("=HEX2OCT(\"FF\")", &c), Variant::Str("377".into()));
    assert_eq!(calc("=OCT2HEX(\"377\")", &c), Variant::Str("FF".into()));
    assert_eq!(calc("=DEC2BIN(512)", &c), Variant::Error(ExcelError::Num));
    assert_eq!(calc("=DEC2BIN(10,3)", &c), Variant::Error(ExcelError::Num));
}

#[test]
fn test_complex_number_functions() {
    let c = CellMap::new();
    assert_eq!(calc("=COMPLEX(3,4)", &c), Variant::Str("3+4i".into()));
    assert_eq!(calc("=COMPLEX(3,-1,\"j\")", &c), Variant::Str("3-j".into()));
    assert_eq!(calc("=IMREAL(\"-3-4j\")", &c), Variant::Integer(-3));
    assert_eq!(calc("=IMAGINARY(\"-3-4j\")", &c), Variant::Integer(-4));
    match calc("=IMARGUMENT(\"0+1i\")", &c) {
        Variant::Float(value) => {
            assert!((value - std::f64::consts::FRAC_PI_2).abs() < 1e-12)
        }
        other => panic!("IMARGUMENT unexpected: {:?}", other),
    }
    assert_eq!(
        calc("=IMARGUMENT(\"0\")", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(calc("=IMABS(\"3+4i\")", &c), Variant::Integer(5));
    assert_eq!(
        calc("=IMSUM(\"1+2j\",\"3+4j\")", &c),
        Variant::Str("4+6j".into())
    );
    assert_eq!(
        calc("=IMSUB(\"5+4i\",\"2+1i\")", &c),
        Variant::Str("3+3i".into())
    );
    assert_eq!(
        calc("=IMPRODUCT(\"1+2i\",\"3+4i\")", &c),
        Variant::Str("-5+10i".into())
    );
    assert_eq!(
        calc("=IMDIV(\"1+2i\",\"1+1i\")", &c),
        Variant::Str("1.5+0.5i".into())
    );
    assert_eq!(
        calc("=IMDIV(\"1+2i\",\"0\")", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(
        calc("=IMCONJUGATE(\"3+4i\")", &c),
        Variant::Str("3-4i".into())
    );
    assert_eq!(calc("=IMEXP(\"0\")", &c), Variant::Str("1".into()));
    assert_eq!(calc("=IMLN(\"1\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMLOG10(\"1\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMLOG2(\"2\")", &c), Variant::Str("1".into()));
    // Excel goes through the polar form, so the real part is not quite 0.
    assert_eq!(
        calc("=IMSQRT(\"-1\")", &c),
        Variant::Str("6.12323399573677E-17+i".into())
    );
    assert_eq!(calc("=IMPOWER(\"2\",\"2\")", &c), Variant::Str("4".into()));
    assert_eq!(calc("=IMSIN(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMCOS(\"0\")", &c), Variant::Str("1".into()));
    assert_eq!(calc("=IMTAN(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMSINH(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMCOSH(\"0\")", &c), Variant::Str("1".into()));
    assert_eq!(calc("=IMTANH(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMSEC(\"0\")", &c), Variant::Str("1".into()));
    assert!(evaluate(&fparse("=IMCSC(\"0\")").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=IMCOT(\"0\")").unwrap(), &c).is_err());
    assert_eq!(calc("=IMASIN(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMACOS(\"1\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMATAN(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMASINH(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMACOSH(\"1\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMATANH(\"0\")", &c), Variant::Str("0".into()));
    assert_eq!(calc("=IMSECH(\"0\")", &c), Variant::Str("1".into()));
    assert!(evaluate(&fparse("=IMCSCH(\"0\")").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=IMCOTH(\"0\")").unwrap(), &c).is_err());
}

#[test]
fn test_series_and_reference_functions() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
    ]);
    assert_eq!(calc("=SERIESSUM(2,0,1,A1:A3)", &c), Variant::Integer(17));
    assert_eq!(calc("=ISREF(A1)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISREF(A1:A3)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISREF(1+2)", &c), Variant::Boolean(false));
    assert_eq!(calc("=ISREF(INDIRECT(\"A1\"))", &c), Variant::Boolean(true));
    assert_eq!(calc("=SHEET()", &c), Variant::Integer(1));
    assert_eq!(calc("=SHEET(A1)", &c), Variant::Integer(1));
    assert_eq!(calc("=SHEETS()", &c), Variant::Integer(1));
    assert_eq!(calc("=SHEETS(A1:A3)", &c), Variant::Integer(1));
    assert_eq!(calc("=ISOMITTED(42)", &c), Variant::Boolean(false));
    assert_eq!(calc("=PERCENTOF(A1:A2,A1:A3)", &c), Variant::Float(0.5));
    assert_eq!(
        with_sheet_context(3, 5, || calc("=SHEET()", &c)),
        Variant::Integer(3)
    );
    assert_eq!(
        with_sheet_context(3, 5, || calc("=SHEETS()", &c)),
        Variant::Integer(5)
    );
    let mut formula_cells = c.clone();
    formula_cells.insert(
        (2, 1),
        CellContent {
            formula: Some("=A1*2".into()),
            value: Variant::Integer(2),
        },
    );
    assert_eq!(
        calc("=ISFORMULA(A1)", &formula_cells),
        Variant::Boolean(false)
    );
    assert_eq!(
        calc("=ISFORMULA(A2)", &formula_cells),
        Variant::Boolean(true)
    );
    assert_eq!(
        calc("=ISFORMULA(A1:A2)", &formula_cells),
        Variant::Array(vec![Variant::Boolean(false), Variant::Boolean(true)].into())
    );
}

#[test]
fn test_getpivotdata_on_bounded_rendered_pivot_grid() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("Region".into())),
        ((1, 2), Variant::Str("Sales".into())),
        ((2, 1), Variant::Str("East".into())),
        ((2, 2), Variant::Integer(10)),
        ((3, 1), Variant::Str("West".into())),
        ((3, 2), Variant::Integer(20)),
        ((4, 1), Variant::Str("Grand Total".into())),
        ((4, 2), Variant::Integer(30)),
    ]);
    assert_eq!(
        calc("=GETPIVOTDATA(\"Sales\",A1,\"Region\",\"East\")", &c),
        Variant::Integer(10)
    );
    assert_eq!(
        calc("=GETPIVOTDATA(\"Sales\",A1)", &c),
        Variant::Integer(30)
    );
    assert_eq!(
        calc("=GETPIVOTDATA(\"Missing\",A1)", &c),
        Variant::Error(ExcelError::Ref)
    );

    let c = cells_from(&[
        ((1, 1), Variant::Str("Sum of Sales".into())),
        ((1, 2), Variant::Str("Region".into())),
        ((1, 3), Variant::Str("East".into())),
        ((1, 4), Variant::Str("West".into())),
        ((1, 5), Variant::Str("Grand Total".into())),
        ((2, 1), Variant::Str("Product".into())),
        ((3, 1), Variant::Str("A".into())),
        ((3, 3), Variant::Integer(12)),
        ((3, 4), Variant::Integer(8)),
        ((3, 5), Variant::Integer(20)),
        ((4, 1), Variant::Str("Grand Total".into())),
        ((4, 3), Variant::Integer(30)),
        ((4, 4), Variant::Integer(25)),
        ((4, 5), Variant::Integer(55)),
    ]);
    assert_eq!(
        calc("=GETPIVOTDATA(\"Sales\",A1,\"Region\",\"East\")", &c),
        Variant::Integer(30)
    );
    assert_eq!(
        calc("=GETPIVOTDATA(\"Sales\",A1,\"Region\",\"West\")", &c),
        Variant::Integer(25)
    );
    assert_eq!(
        calc("=GETPIVOTDATA(\"Sales\",A1)", &c),
        Variant::Integer(55)
    );
}

#[test]
fn test_extended_trigonometry() {
    let c = CellMap::new();
    assert_eq!(calc("=SINH(0)", &c), Variant::Integer(0));
    assert_eq!(calc("=COSH(0)", &c), Variant::Integer(1));
    assert_eq!(calc("=TANH(0)", &c), Variant::Integer(0));
    assert_eq!(calc("=SECH(0)", &c), Variant::Integer(1));
    match calc("=ACOT(1)", &c) {
        Variant::Float(value) => assert!((value - std::f64::consts::FRAC_PI_4).abs() < 1e-12),
        other => panic!("ACOT: {:?}", other),
    }
    match calc("=ACOTH(2)", &c) {
        Variant::Float(value) => assert!((value - 0.5493061443340549).abs() < 1e-12),
        other => panic!("ACOTH: {:?}", other),
    }
    assert_eq!(calc("=ACOSH(0.5)", &c), Variant::Error(ExcelError::Num));
    assert_eq!(calc("=ATANH(1)", &c), Variant::Error(ExcelError::Num));
    assert_eq!(calc("=COT(0)", &c), Variant::Error(ExcelError::DivZero));
    assert_eq!(calc("=COTH(0)", &c), Variant::Error(ExcelError::DivZero));
}

#[test]
fn test_combinatorics_and_pairwise_sums() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((1, 2), Variant::Integer(3)),
        ((2, 2), Variant::Integer(2)),
        ((3, 2), Variant::Integer(1)),
    ]);
    assert_eq!(calc("=COMBINA(5,2)", &c), Variant::Integer(15));
    assert_eq!(calc("=FACTDOUBLE(7)", &c), Variant::Integer(105));
    assert_eq!(calc("=MULTINOMIAL(2,3,1)", &c), Variant::Integer(60));
    assert_eq!(calc("=SUMX2MY2(A1:A3,B1:B3)", &c), Variant::Integer(0));
    assert_eq!(calc("=SUMX2PY2(A1:A3,B1:B3)", &c), Variant::Integer(28));
    assert_eq!(calc("=SUMXMY2(A1:A3,B1:B3)", &c), Variant::Integer(8));
}

#[test]
fn test_rounding_family() {
    let c = CellMap::new();
    assert_eq!(calc("=EVEN(3.1)", &c), Variant::Integer(4));
    assert_eq!(calc("=EVEN(-3.1)", &c), Variant::Integer(-4));
    assert_eq!(calc("=ODD(2.1)", &c), Variant::Integer(3));
    assert_eq!(calc("=ODD(-2.1)", &c), Variant::Integer(-3));
    assert_eq!(calc("=CEILING.PRECISE(-4.3,2)", &c), Variant::Integer(-4));
    assert_eq!(calc("=FLOOR.PRECISE(-4.3,2)", &c), Variant::Integer(-6));
    assert_eq!(calc("=ISO.CEILING(4.1,2)", &c), Variant::Integer(6));
    assert_eq!(
        calc("=ECMA.CEILING(-4.3,2)", &c),
        calc("=CEILING.PRECISE(-4.3,2)", &c)
    );
    assert_eq!(calc("=ISO.FLOOR(4.1,2)", &c), Variant::Integer(4));
}

#[test]
fn test_cell_ref() {
    let c = cells_from(&[((1, 1), Variant::Integer(42))]);
    assert_eq!(calc("=A1", &c), Variant::Integer(42));
    assert_eq!(calc("=B1", &c), Variant::Empty);
}

// ── 0.14.0-A2: cross-sheet references parse but never silently evaluate ──

#[test]
fn evaluating_a_qualified_cell_ref_is_an_explicit_error_not_a_wrong_answer() {
    // Sheet2!A1 must never be silently read as if it were this sheet's
    // own A1 -- `cells` here has no sheet dimension at all, so reading it
    // that way would be a real correctness bug, not a missing feature.
    let c = cells_from(&[((1, 1), Variant::Integer(999))]);
    let expr = fparse("=Sheet2!A1").unwrap();
    let err = evaluate(&expr, &c).unwrap_err();
    assert!(err.contains("cross-sheet"), "unexpected error text: {err}");
}

#[test]
fn a_qualified_ref_nested_inside_a_function_call_still_trips_the_guard() {
    let c = CellMap::new();
    let expr = fparse("=SUM(Sheet2!A1:A3)").unwrap();
    assert!(evaluate(&expr, &c).is_err());
}

#[test]
fn a_qualified_ref_nested_inside_a_binop_still_trips_the_guard() {
    let c = CellMap::new();
    let expr = fparse("=1+Sheet2!A1").unwrap();
    assert!(evaluate(&expr, &c).is_err());
}

#[test]
fn a_formula_with_no_qualified_ref_anywhere_still_evaluates_normally() {
    // Regression: the guard must not over-trigger on ordinary formulas.
    let c = cells_from(&[((1, 1), Variant::Integer(1)), ((2, 1), Variant::Integer(2))]);
    assert_eq!(calc("=SUM(A1:A2)+1", &c), Variant::Integer(4));
}

#[test]
fn test_sum() {
    // (row, col): A1=(1,1), A2=(2,1), A3=(3,1)
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
    ]);
    assert_eq!(calc("=SUM(A1:A3)", &c), Variant::Integer(6));
    assert_eq!(calc("=SUM(SEQUENCE(2,3))", &c), Variant::Integer(21));
    assert_eq!(calc("=SUM(SEQUENCE(2,3)+1)", &c), Variant::Integer(27));
    assert_eq!(calc("=SUM(-SEQUENCE(2,3))", &c), Variant::Integer(-21));
    assert_eq!(calc("=SUM(-SEQUENCE(2,3)+1)", &c), Variant::Integer(-15));
    assert_eq!(
        calc("=SUM(SEQUENCE(2,1)+SEQUENCE(1,2))", &c),
        Variant::Integer(12)
    );
    assert_eq!(
        calc("=SUM(SEQUENCE(2)+SEQUENCE(3))", &c),
        Variant::Error(ExcelError::Value)
    );
    let with_error = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Error(ExcelError::DivZero)),
    ]);
    assert_eq!(
        calc("=SUM(A1:A2)", &with_error),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(calc("=SUM(1/0,2)", &c), Variant::Error(ExcelError::DivZero));
    assert_eq!(
        calc("=SUM(CHOOSE(SEQUENCE(2),1,1/0))", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(
        calc("=SUM(SEQUENCE(2,3)+1/0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(calc("=SUM(IF(SEQUENCE(2),1,1/0))", &c), Variant::Integer(2));
}

#[test]
fn test_average() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=AVERAGE(A1:A3)", &c), Variant::Float(20.0));
    assert_eq!(
        calc("=AVERAGE(CHOOSE(SEQUENCE(2),1,1/0))", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(calc("=MIN(\"1\",TRUE)", &c), Variant::Integer(1));
    assert_eq!(calc("=MAX(\"1\",TRUE)", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNT(\"1\")", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNT(TRUE)", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNT(\"x\")", &c), Variant::Integer(0));
    let with_error = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Error(ExcelError::NA)),
    ]);
    assert_eq!(
        calc("=AVERAGE(A1:A2)", &with_error),
        Variant::Error(ExcelError::NA)
    );
    match calc("=AVERAGEA(1,TRUE,\"x\")", &c) {
        Variant::Float(value) => assert!((value - 2.0 / 3.0).abs() < 1e-12),
        other => panic!("AVERAGEA: {:?}", other),
    }
    assert_eq!(calc("=MINA(1,TRUE,\"x\")", &c), Variant::Integer(0));
    assert_eq!(calc("=MAXA(1,TRUE,\"x\")", &c), Variant::Integer(1));
    assert_eq!(
        calc("=AVERAGEA(CHOOSE(SEQUENCE(2),1,2))", &c),
        Variant::Float(1.5)
    );
    assert_eq!(
        calc("=MINA(CHOOSE(SEQUENCE(2),3,1))", &c),
        Variant::Integer(1)
    );
    assert_eq!(
        calc("=MAXA(CHOOSE(SEQUENCE(2),3,1))", &c),
        Variant::Integer(3)
    );
    assert_eq!(
        calc("=AVERAGEA(CHOOSE(SEQUENCE(2),1,1/0))", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert!(matches!(
        calc("=VARA(1,2,TRUE,\"x\")", &c),
        Variant::Float(value) if (value - (2.0 / 3.0)).abs() < 1e-12
    ));
    assert!(matches!(
        calc("=VARPA(1,2,TRUE,\"x\")", &c),
        Variant::Float(value) if (value - 0.5).abs() < 1e-12
    ));
    assert_eq!(calc("=ISEVEN(3.9)", &c), Variant::Boolean(false));
    assert_eq!(calc("=ISODD(-3.9)", &c), Variant::Boolean(true));
}

#[test]
fn test_min_max() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(5)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(8)),
    ]);
    assert_eq!(calc("=MIN(A1:A3)", &c), Variant::Integer(2));
    assert_eq!(calc("=MAX(A1:A3)", &c), Variant::Integer(8));
    let with_error = cells_from(&[
        ((1, 1), Variant::Integer(5)),
        ((2, 1), Variant::Error(ExcelError::Value)),
    ]);
    assert_eq!(
        calc("=MIN(A1:A2)", &with_error),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=MAX(A1:A2)", &with_error),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_count_counta() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Str("hi".into())),
        // (3,1) is absent → Empty by default
    ]);
    assert_eq!(calc("=COUNT(A1:A3)", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNTA(A1:A3)", &c), Variant::Integer(2));
    assert_eq!(calc("=COUNT(\"1\")", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNT(TRUE)", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNT(\"x\")", &c), Variant::Integer(0));
    assert_eq!(calc("=COUNTA(\"\")", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNTA(1/0)", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNT(SEQUENCE(2,3))", &c), Variant::Integer(6));
    assert_eq!(calc("=COUNTA(SEQUENCE(2,3))", &c), Variant::Integer(6));
    assert_eq!(calc("=COUNT(SEQUENCE(3))", &c), Variant::Integer(3));
    assert_eq!(
        calc("=COUNTA(CHOOSE(SEQUENCE(2),\"x\",\"\"))", &c),
        Variant::Integer(2)
    );
    assert_eq!(
        calc("=COUNT(CHOOSE(SEQUENCE(2),1,1/0))", &c),
        Variant::Integer(1)
    );
    assert_eq!(
        calc("=COUNTA(CHOOSE(SEQUENCE(2),1,1/0))", &c),
        Variant::Integer(2)
    );
}

#[test]
fn test_if() {
    let c = cells_from(&[((1, 1), Variant::Integer(5))]);
    assert_eq!(
        calc("=IF(A1>3,\"yes\",\"no\")", &c),
        Variant::Str("yes".into())
    );
    assert_eq!(
        calc("=IF(A1>10,\"yes\",\"no\")", &c),
        Variant::Str("no".into())
    );
    assert_eq!(
        calc("=IF(1/0,\"yes\",\"no\")", &c),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_unit_and_roman_conversions() {
    let c = CellMap::new();
    assert_eq!(calc("=CONVERT(1,\"km\",\"m\")", &c), Variant::Integer(1000));
    assert_eq!(calc("=CONVERT(32,\"F\",\"C\")", &c), Variant::Integer(0));
    assert!(matches!(
        calc("=CONVERT(1,\"kWh\",\"J\")", &c),
        Variant::Integer(3600000)
    ));
    assert!(matches!(
        calc("=CONVERT(1,\"N\",\"dyn\")", &c),
        Variant::Float(value) if (value - 100000.0).abs() < 1e-9
    ));
    assert_eq!(
        calc("=CONVERT(1,\"GHz\",\"MHz\")", &c),
        Variant::Integer(1000)
    );
    assert_eq!(
        calc("=CONVERT(1,\"byte\",\"bit\")", &c),
        Variant::Integer(8)
    );
    assert!(matches!(
        calc("=CONVERT(1,\"m\",\"N\")", &c),
        Variant::Error(ExcelError::NA)
    ));
    assert_eq!(
        calc("=CONVERT(1,\"m\",\"s\")", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(calc("=ROMAN(1999)", &c), Variant::Str("MCMXCIX".into()));
    assert_eq!(calc("=ARABIC(\"mcmxcix\")", &c), Variant::Integer(1999));
    assert_eq!(calc("=ROMAN(4000)", &c), Variant::Error(ExcelError::Value));
    assert_eq!(calc("=ARABIC(\"IC\")", &c), Variant::Integer(99));
}

#[test]
fn test_and_or_not() {
    let c = CellMap::new();
    assert_eq!(calc("=TRUE()", &c), Variant::Boolean(true));
    assert_eq!(calc("=FALSE()", &c), Variant::Boolean(false));
    assert_eq!(calc("=AND(TRUE,TRUE)", &c), Variant::Boolean(true));
    assert_eq!(calc("=AND(TRUE,FALSE)", &c), Variant::Boolean(false));
    assert_eq!(calc("=OR(FALSE,TRUE)", &c), Variant::Boolean(true));
    assert_eq!(calc("=NOT(TRUE)", &c), Variant::Boolean(false));
    assert_eq!(
        calc("=AND(CHOOSE(SEQUENCE(2),TRUE,FALSE),TRUE)", &c),
        Variant::Boolean(false)
    );
    assert_eq!(
        calc("=OR(CHOOSE(SEQUENCE(2),FALSE,TRUE),FALSE)", &c),
        Variant::Boolean(true)
    );
    assert_eq!(
        calc("=NOT(CHOOSE(SEQUENCE(2),TRUE,FALSE))", &c),
        Variant::Array(vec![Variant::Boolean(false), Variant::Boolean(true)].into())
    );
    assert_eq!(
        calc("=XOR(CHOOSE(SEQUENCE(3),TRUE,FALSE,TRUE),FALSE)", &c),
        Variant::Boolean(false)
    );
    assert_eq!(
        calc("=IFERROR(NOT(CHOOSE(SEQUENCE(2),1/0,TRUE)),99)", &c),
        Variant::Array(vec![Variant::Integer(99), Variant::Boolean(false)].into())
    );
    assert_eq!(calc("=NOT(1/0)", &c), Variant::Error(ExcelError::DivZero));
    assert_eq!(
        calc("=AND(FALSE,1/0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(
        calc("=OR(TRUE,1/0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(
        calc("=IFERROR(AND(FALSE,1/0),99)", &c),
        Variant::Integer(99)
    );
}

#[test]
fn test_detectlanguage_is_local_and_conservative() {
    let c = CellMap::new();
    assert_eq!(
        calc("=DETECTLANGUAGE(\"Hello world and the test\")", &c),
        Variant::Str("en".into())
    );
    assert_eq!(
        calc("=DETECTLANGUAGE(\"こんにちは世界\")", &c),
        Variant::Str("ja".into())
    );
    assert_eq!(
        calc("=DETECTLANGUAGE(\"12345\")", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=DETECTLANGUAGE(42)", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_iferror() {
    let c = CellMap::new();
    assert_eq!(calc("=IFERROR(1/0,99)", &c), Variant::Integer(99));
    assert_eq!(calc("=IFERROR(10,99)", &c), Variant::Integer(10));
}

#[test]
fn test_ifna_only_handles_na_and_keeps_other_errors() {
    let c = CellMap::new();
    assert_eq!(calc("=IFNA(NA(),99)", &c), Variant::Integer(99));
    assert_eq!(
        calc("=IFNA(1/0,99)", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(calc("=IFNA(10,99)", &c), Variant::Integer(10));
}

#[test]
fn test_iferror_and_ifna_map_array_errors_elementwise() {
    let c = CellMap::new();
    assert_eq!(
        calc("=IFERROR(CHOOSE(SEQUENCE(2),1/0,NA()),99)", &c),
        Variant::Array(vec![Variant::Integer(99), Variant::Integer(99)].into())
    );
    assert_eq!(
        calc("=IFNA(CHOOSE(SEQUENCE(2),1/0,NA()),99)", &c),
        Variant::Array(vec![Variant::Error(ExcelError::DivZero), Variant::Integer(99)].into())
    );
}

#[test]
fn test_string_functions() {
    let c = CellMap::new();
    assert_eq!(calc("=LEFT(\"hello\",3)", &c), Variant::Str("hel".into()));
    assert_eq!(calc("=RIGHT(\"hello\",2)", &c), Variant::Str("lo".into()));
    assert_eq!(calc("=MID(\"hello\",2,3)", &c), Variant::Str("ell".into()));
    assert_eq!(calc("=LEN(\"hello\")", &c), Variant::Integer(5));
    assert_eq!(
        calc("=CONCATENATE(\"A\",\"B\",\"C\")", &c),
        Variant::Str("ABC".into())
    );
    assert_eq!(
        calc("=HYPERLINK(\"https://example.test\",\"open\")", &c),
        Variant::Str("open".into())
    );
    assert_eq!(
        calc("=HYPERLINK(\"Sheet1!A1\")", &c),
        Variant::Str("Sheet1!A1".into())
    );
    assert_eq!(calc("=PHONETIC(\"東京\")", &c), Variant::Str("東京".into()));
    assert_eq!(calc("=PHONETIC(42)", &c), Variant::Error(ExcelError::Value));
    assert_eq!(
        calc("=ENCODEURL(\"hello world/a?x=1\")", &c),
        Variant::Str("hello%20world%2Fa%3Fx%3D1".into())
    );
    assert_eq!(
        calc("=ENCODEURL(\"東京\")", &c),
        Variant::Str("%E6%9D%B1%E4%BA%AC".into())
    );
    assert_eq!(
        calc("=REGEXTEST(\"Invoice-42\",\"[0-9]+\")", &c),
        Variant::Boolean(true)
    );
    assert_eq!(
        calc("=REGEXTEST(\"Invoice-AB\",\"[0-9]+\")", &c),
        Variant::Boolean(false)
    );
    assert_eq!(
        calc(
            "=REGEXEXTRACT(\"Invoice-42\",\"([A-Za-z]+)-([0-9]+)\",2)",
            &c
        ),
        Variant::Array(vec![Variant::Str("Invoice".into()), Variant::Str("42".into())].into())
    );
    assert_eq!(
        calc("=REGEXREPLACE(\"a1 b22\",\"[0-9]+\",\"#\")", &c),
        Variant::Str("a# b#".into())
    );
    assert_eq!(
        calc("=ARRAYTOTEXT(SEQUENCE(3))", &c),
        Variant::Str("1, 2, 3".into())
    );
    assert_eq!(
        calc("=ARRAYTOTEXT(TEXTSPLIT(\"a,b\",\",\"),1)", &c),
        Variant::Str("{\"a\",\"b\"}".into())
    );
}

#[test]
fn test_concat_operator() {
    let c = CellMap::new();
    assert_eq!(
        calc("=\"Hello\"&\" \"&\"World\"", &c),
        Variant::Str("Hello World".into())
    );
}

#[test]
fn test_text_format() {
    let c = CellMap::new();
    assert_eq!(
        calc("=TEXT(3.14159,\"0.00\")", &c),
        Variant::Str("3.14".into())
    );
    assert_eq!(calc("=TEXT(0.5,\"0%\")", &c), Variant::Str("50%".into()));
    assert_eq!(
        calc("=TEXT(1234567.891,\"#,##0.00\")", &c),
        Variant::Str("1,234,567.89".into())
    );
    assert_eq!(
        calc("=TEXT(\"12.5\",\"0.0\")", &c),
        Variant::Str("12.5".into())
    );
    assert_eq!(calc("=TEXT(\"ab\",\"0.0\")", &c), Variant::Str("ab".into()));
    assert_eq!(calc("=TEXT(TRUE,\"0\")", &c), Variant::Str("TRUE".into()));
    assert_eq!(
        calc("=TEXT(1/0,\"0\")", &c),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_vlookup_exact() {
    // (row, col): A1=(1,1), B1=(1,2), A2=(2,1), B2=(2,2), A3=(3,1), B3=(3,2)
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("one".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("two".into())),
        ((3, 1), Variant::Integer(3)),
        ((3, 2), Variant::Str("three".into())),
    ]);
    assert_eq!(
        calc("=VLOOKUP(2,A1:B3,2,FALSE)", &c),
        Variant::Str("two".into())
    );
}

#[test]
fn test_index() {
    // (row, col): A1=(1,1)=10, B1=(1,2)=20, A2=(2,1)=30, B2=(2,2)=40
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((1, 2), Variant::Integer(20)),
        ((2, 1), Variant::Integer(30)),
        ((2, 2), Variant::Integer(40)),
    ]);
    // INDEX(A1:B2, 2, 1) = row 2 col 1 of range = A2 = 30
    assert_eq!(calc("=INDEX(A1:B2,2,1)", &c), Variant::Integer(30));
    assert_eq!(calc("=INDEX(SEQUENCE(2,2),2,2)", &c), Variant::Integer(4));
    assert_eq!(
        calc("=INDEX(A1:B2,-1,1)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=INDEX(A1:B2,3,1)", &c),
        Variant::Error(ExcelError::Ref)
    );
    assert_eq!(
        calc("=INDEX(A1:B2,1,3)", &c),
        Variant::Error(ExcelError::Ref)
    );
    assert_eq!(
        calc("=INDEX(A1:B2,0,2)", &c),
        Variant::Array(vec![Variant::Integer(20), Variant::Integer(40)].into())
    );
    assert_eq!(
        calc("=INDEX(A1:B2,2,0)", &c),
        Variant::Array(vec![Variant::Integer(30), Variant::Integer(40)].into())
    );
    assert_eq!(
        calc("=INDEX(A1:B2,0,0)", &c),
        Variant::Array(
            vec![
                Variant::Integer(10),
                Variant::Integer(20),
                Variant::Integer(30),
                Variant::Integer(40),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=INDEX(A1:B2,1.5,1)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=INDEX(A1:B2,1,1.5)", &c),
        Variant::Error(ExcelError::Value)
    );
    // Bounded reference-form support: this parser has one explicit range
    // per INDEX call, so area 1 is valid and other areas fail closed.
    assert_eq!(calc("=INDEX(A1:B2,2,2,1)", &c), Variant::Integer(40));
    assert_eq!(
        calc("=INDEX(A1:B2,1,1,2)", &c),
        Variant::Error(ExcelError::Ref)
    );
    assert_eq!(
        calc("=INDEX(A1:B2,1,1,1.5)", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_match_exact() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=MATCH(20,A1:A3,0)", &c), Variant::Integer(2));
    let text = cells_from(&[
        ((1, 1), Variant::Str("Alpha".into())),
        ((2, 1), Variant::Str("Beta".into())),
    ]);
    assert_eq!(calc("=MATCH(\"a*\",A1:A2,0)", &text), Variant::Integer(1));
    let literal = cells_from(&[
        ((1, 1), Variant::Str("rate*".into())),
        ((2, 1), Variant::Str("rate?".into())),
        ((3, 1), Variant::Str("rate~".into())),
    ]);
    assert_eq!(
        calc("=MATCH(\"rate~*\",A1:A3,0)", &literal),
        Variant::Integer(1)
    );
    assert_eq!(
        calc("=MATCH(\"rate~?\",A1:A3,0)", &literal),
        Variant::Integer(2)
    );
    assert_eq!(
        calc("=MATCH(\"rate~~\",A1:A3,0)", &literal),
        Variant::Integer(3)
    );
    assert_eq!(
        calc("=MATCH(\"Alpha\",A1:A2,9)", &text),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=MATCH(\"Alpha\",A1:A2,0.5)", &text),
        Variant::Error(ExcelError::Value)
    );

    let ascending = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=MATCH(25,A1:A3,1)", &ascending), Variant::Integer(2));
    assert_eq!(
        calc("=MATCH(25,A1:A3,-1)", &ascending),
        Variant::Error(ExcelError::NA)
    );

    let descending = cells_from(&[
        ((1, 1), Variant::Integer(30)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(10)),
    ]);
    assert_eq!(
        calc("=MATCH(25,A1:A3,-1)", &descending),
        Variant::Integer(1)
    );
    assert_eq!(calc("=MATCH(25,A1:A3,1)", &descending), Variant::Integer(3));

    let incomparable = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Error(ExcelError::DivZero)),
    ]);
    // an error in the lookup column is skipped, as in Excel
    assert_eq!(
        calc("=MATCH(20,A1:A2,1)", &incomparable),
        Variant::Integer(1)
    );

    let matrix = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(2)),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=MATCH(2,A1:B2,0)", &matrix),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_lenb() {
    let c = CellMap::new();
    assert_eq!(calc("=LENB(\"ABC\")", &c), Variant::Integer(3));
    assert_eq!(calc("=LENB(\"日本語\")", &c), Variant::Integer(6));
    assert_eq!(calc("=LENB(\"A日\")", &c), Variant::Integer(3));
    assert_eq!(calc("=LENB(\"\")", &c), Variant::Integer(0));
}

#[test]
fn test_leftb() {
    let c = CellMap::new();
    assert_eq!(calc("=LEFTB(\"ABC\",2)", &c), Variant::Str("AB".into()));
    assert_eq!(
        calc("=LEFTB(\"日本語\",4)", &c),
        Variant::Str("日本".into())
    );
    assert_eq!(calc("=LEFTB(\"日本語\",3)", &c), Variant::Str("日".into()));
    assert_eq!(calc("=LEFTB(\"ABC\",0)", &c), Variant::Str("".into()));
}

#[test]
fn test_rightb() {
    let c = CellMap::new();
    assert_eq!(calc("=RIGHTB(\"ABC\",2)", &c), Variant::Str("BC".into()));
    assert_eq!(
        calc("=RIGHTB(\"日本語\",4)", &c),
        Variant::Str("本語".into())
    );
    assert_eq!(calc("=RIGHTB(\"日本語\",3)", &c), Variant::Str("語".into()));
    assert_eq!(calc("=RIGHTB(\"ABC\",0)", &c), Variant::Str("".into()));
}

#[test]
fn test_midb() {
    let c = CellMap::new();
    assert_eq!(calc("=MIDB(\"日本語\",3,2)", &c), Variant::Str("本".into()));
    assert_eq!(calc("=MIDB(\"ABC\",2,2)", &c), Variant::Str("BC".into()));
    assert_eq!(
        calc("=MIDB(\"日本語\",1,4)", &c),
        Variant::Str("日本".into())
    );
}

#[test]
fn test_round() {
    let c = CellMap::new();
    assert_eq!(calc("=ROUND(2.5,0)", &c), Variant::Integer(3));
    assert_eq!(calc("=ROUND(-2.5,0)", &c), Variant::Integer(-3));
    assert_eq!(calc("=ROUND(2.15,1)", &c), Variant::Float(2.2));
    assert_eq!(calc("=ROUND(1234,-2)", &c), Variant::Integer(1200));
    assert_eq!(calc("=ROUND(3.0,0)", &c), Variant::Integer(3));
}

#[test]
fn test_roundup() {
    let c = CellMap::new();
    assert_eq!(calc("=ROUNDUP(2.1,0)", &c), Variant::Integer(3));
    assert_eq!(calc("=ROUNDUP(-2.1,0)", &c), Variant::Integer(-3));
    assert_eq!(calc("=ROUNDUP(2.0,0)", &c), Variant::Integer(2));
    assert_eq!(calc("=ROUNDUP(1.23,1)", &c), Variant::Float(1.3));
}

#[test]
fn test_rounddown() {
    let c = CellMap::new();
    assert_eq!(calc("=ROUNDDOWN(2.9,0)", &c), Variant::Integer(2));
    assert_eq!(calc("=ROUNDDOWN(-2.9,0)", &c), Variant::Integer(-2));
    assert_eq!(calc("=ROUNDDOWN(1.99,1)", &c), Variant::Float(1.9));
    assert_eq!(calc("=ROUNDDOWN(1234,-2)", &c), Variant::Integer(1200));
}

#[test]
fn test_countif() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(10)),
        ((4, 1), Variant::Str("apple".into())),
    ]);
    assert_eq!(calc("=COUNTIF(A1:A3,10)", &c), Variant::Integer(2));
    assert_eq!(calc("=COUNTIF(A1:A3,\">10\")", &c), Variant::Integer(1));
    assert_eq!(calc("=COUNTIF(A1:A4,\"apple\")", &c), Variant::Integer(1));
    assert_eq!(
        calc("=COUNTIF(SEQUENCE(3),\">1\")", &c),
        Variant::Integer(2)
    );
}

#[test]
fn test_sumif() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Integer(10)),
        ((2, 1), Variant::Str("b".into())),
        ((2, 2), Variant::Integer(20)),
        ((3, 1), Variant::Str("a".into())),
        ((3, 2), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=SUMIF(A1:A3,\"a\",B1:B3)", &c), Variant::Integer(40));
    assert_eq!(calc("=SUMIF(B1:B3,\">10\")", &c), Variant::Integer(50));
    assert_eq!(
        calc("=SUMIF(SEQUENCE(3),\">1\",SEQUENCE(3))", &c),
        Variant::Integer(5)
    );
    let with_error = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Error(ExcelError::DivZero)),
    ]);
    assert_eq!(
        calc("=SUMIF(A1:A1,\"a\",B1:B1)", &with_error),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_sumifs_countifs() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Integer(10)),
        ((2, 1), Variant::Str("b".into())),
        ((2, 2), Variant::Integer(20)),
        ((3, 1), Variant::Str("a".into())),
        ((3, 2), Variant::Integer(30)),
    ]);
    assert_eq!(
        calc("=SUMIFS(B1:B3,A1:A3,\"a\",B1:B3,\">10\")", &c),
        Variant::Integer(30)
    );
    assert_eq!(
        calc("=SUMIFS(SEQUENCE(3),SEQUENCE(3),\">1\")", &c),
        Variant::Integer(5)
    );
    let with_error = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Error(ExcelError::NA)),
    ]);
    assert_eq!(
        calc("=SUMIFS(B1:B1,A1:A1,\"a\")", &with_error),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=COUNTIFS(A1:A3,\"a\",B1:B3,\">10\")", &c),
        Variant::Integer(1)
    );
    // Equal element counts are not enough: Excel requires matching
    // rectangular dimensions for every criteria range.
    assert_eq!(
        calc("=SUMIFS(B1:C2,A1:A4,\"a\")", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=COUNTIFS(A1:B2,\"a\",A1:A4,\"a\")", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=AVERAGEIFS(B1:B3,A1:B2,\"a\")", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=MAXIFS(B1:B3,A1:B2,\"a\")", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=MINIFS(B1:B3,A1:B2,\"a\")", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_median() {
    let c = CellMap::new();
    assert_eq!(calc("=MEDIAN(1,3,2)", &c), Variant::Integer(2));
    assert_eq!(calc("=MEDIAN(1,2,3,4)", &c), Variant::Float(2.5));
    assert_eq!(
        calc("=MEDIAN(CHOOSE(SEQUENCE(2),1,1/0))", &c),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_mode_mult() {
    let c = CellMap::new();
    assert_eq!(
        calc("=MODE.MULT(1,2,2,3,3)", &c),
        Variant::Array(vec![Variant::Integer(2), Variant::Integer(3)].into())
    );
    assert_eq!(calc("=MODE.SNGL(1,2,2,3)", &c), Variant::Integer(2));
}

#[test]
fn test_product() {
    let c = CellMap::new();
    assert_eq!(calc("=PRODUCT(2,3,4)", &c), Variant::Integer(24));
    assert_eq!(calc("=PRODUCT(\"2\",TRUE)", &c), Variant::Integer(2));
    assert_eq!(
        calc("=PRODUCT(2,1/0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_row() {
    let c = CellMap::new();
    assert_eq!(calc("=ROW(A5)", &c), Variant::Integer(5));
    assert_eq!(calc("=ROW()", &c), Variant::Integer(1));
    assert_eq!(calc("=ROW(B3:C7)", &c), Variant::Integer(3));
    assert_eq!(calc("=ROWS(B3:C7)", &c), Variant::Integer(5));
    assert_eq!(calc("=ROWS(B3)", &c), Variant::Integer(1));
    assert_eq!(calc("=ROWS(SEQUENCE(3))", &c), Variant::Integer(3));
    assert_eq!(calc("=ROWS(SEQUENCE(2,3))", &c), Variant::Integer(2));
    assert_eq!(calc("=COLUMNS(SEQUENCE(2,3))", &c), Variant::Integer(3));
    assert_eq!(calc("=ROWS(TRANSPOSE(B3:C7))", &c), Variant::Integer(2));
}

#[test]
fn test_date_serial() {
    let c = CellMap::new();
    // Jan 1 1900 = 1
    assert_eq!(calc("=DATE(1900,1,1)", &c), Variant::Date(1));
    // Jan 1 2000 = 36526
    assert_eq!(calc("=DATE(2000,1,1)", &c), Variant::Date(36526));
    // Excel normalizes month/day overflow and maps a two-digit year.
    assert_eq!(
        calc("=DATE(2020,0,1)", &c),
        Variant::Date(date_to_serial(2019, 12, 1))
    );
    assert_eq!(
        calc("=DATE(2020,13,1)", &c),
        Variant::Date(date_to_serial(2021, 1, 1))
    );
    assert_eq!(
        calc("=DATE(2020,1,0)", &c),
        Variant::Date(date_to_serial(2019, 12, 31))
    );
    assert_eq!(
        calc("=DATE(20,1,1)", &c),
        Variant::Date(date_to_serial(1920, 1, 1))
    );
    assert_eq!(
        calc("=DATE(2020.9,1.9,1.9)", &c),
        Variant::Date(date_to_serial(2020, 1, 1))
    );
}

#[test]
fn test_eomonth() {
    let c = CellMap::new();
    // Jan 1 2000 serial=36526; EOMONTH(36526,0) = Jan 31 2000 = 36556
    assert_eq!(calc("=EOMONTH(DATE(2000,1,1),0)", &c), Variant::Date(36556));
    // EOMONTH(DATE(2000,1,1),1) = Feb 29 2000 (leap) = 36585
    assert_eq!(calc("=EOMONTH(DATE(2000,1,1),1)", &c), Variant::Date(36585));
}

#[test]
fn test_networkdays() {
    let c = CellMap::new();
    // Mon Jan 3 2000 (serial 36528) to Fri Jan 7 2000 (serial 36532) = 5 workdays
    assert_eq!(calc("=NETWORKDAYS(36528,36532)", &c), Variant::Integer(5));
    // Mon Jan 3 to Mon Jan 10 = 6 workdays
    assert_eq!(calc("=NETWORKDAYS(36528,36535)", &c), Variant::Integer(6));
}

#[test]
fn test_rank() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(30)),
        ((3, 1), Variant::Integer(20)),
    ]);
    assert_eq!(calc("=RANK(20,A1:A3,0)", &c), Variant::Integer(2));
    assert_eq!(calc("=RANK(20,A1:A3,1)", &c), Variant::Integer(2));
    assert_eq!(calc("=RANK(30,A1:A3,0)", &c), Variant::Integer(1));
}

#[test]
fn test_ifs() {
    let c = CellMap::new();
    assert_eq!(
        calc("=IFS(FALSE,\"a\",TRUE,\"b\")", &c),
        Variant::Str("b".into())
    );
    assert_eq!(calc("=IFS(TRUE,42,FALSE,99)", &c), Variant::Integer(42));
    assert_eq!(
        calc("=IFS(CHOOSE(SEQUENCE(2),TRUE,FALSE),\"Y\",TRUE,\"N\")", &c),
        Variant::Array(vec![Variant::Str("Y".into()), Variant::Str("N".into())].into())
    );
    assert_eq!(
        calc(
            "=IFS(CHOOSE(SEQUENCE(2),TRUE,FALSE),SEQUENCE(2),TRUE,0)",
            &c
        ),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(0)].into())
    );
}

#[test]
fn test_xlookup() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("one".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("two".into())),
        ((3, 1), Variant::Integer(3)),
        ((3, 2), Variant::Str("three".into())),
    ]);
    assert_eq!(
        calc("=XLOOKUP(2,A1:A3,B1:B3)", &c),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=XLOOKUP(99,A1:A3,B1:B3,\"N/A\")", &c),
        Variant::Str("N/A".into())
    );
    assert_eq!(
        calc("=XLOOKUP(2,A1:A3,B1:B2,\"missing\")", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_xlookup_wildcard_and_binary_search_modes() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("alpha".into())),
        ((1, 2), Variant::Str("A".into())),
        ((2, 1), Variant::Str("beta".into())),
        ((2, 2), Variant::Str("B".into())),
    ]);
    assert_eq!(
        calc("=XLOOKUP(\"a*\",A1:A2,B1:B2,\"missing\",2)", &c),
        Variant::Str("A".into())
    );
    let ascending = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("one".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("two".into())),
        ((3, 1), Variant::Integer(3)),
        ((3, 2), Variant::Str("three".into())),
    ]);
    assert_eq!(
        calc("=XLOOKUP(2,A1:A3,B1:B3,\"missing\",0,2)", &ascending),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=XLOOKUP(0,A1:A3,B1:B3,\"missing\",1,2)", &ascending),
        Variant::Str("one".into())
    );
    let descending = cells_from(&[
        ((1, 1), Variant::Integer(3)),
        ((1, 2), Variant::Str("three".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("two".into())),
        ((3, 1), Variant::Integer(1)),
        ((3, 2), Variant::Str("one".into())),
    ]);
    assert_eq!(
        calc("=XLOOKUP(2,A1:A3,B1:B3,\"missing\",0,-2)", &descending),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=XLOOKUP(4,A1:A3,B1:B3,\"missing\",-1,-2)", &descending),
        Variant::Str("three".into())
    );
    assert_eq!(
        calc("=XLOOKUP(2,A1:A3,B1:B3,\"missing\",0.5)", &ascending),
        Variant::Error(ExcelError::Value)
    );

    let unsorted_ascending = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("one".into())),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Str("three".into())),
        ((3, 1), Variant::Integer(2)),
        ((3, 2), Variant::Str("two".into())),
    ]);
    assert_eq!(
        calc(
            "=XLOOKUP(2,A1:A3,B1:B3,\"missing\",0,2)",
            &unsorted_ascending
        ),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=XMATCH(2,A1:A3,0,2)", &unsorted_ascending),
        Variant::Error(ExcelError::NA)
    );

    let unsorted_descending = cells_from(&[
        ((1, 1), Variant::Integer(3)),
        ((1, 2), Variant::Str("three".into())),
        ((2, 1), Variant::Integer(1)),
        ((2, 2), Variant::Str("one".into())),
        ((3, 1), Variant::Integer(2)),
        ((3, 2), Variant::Str("two".into())),
    ]);
    assert_eq!(
        calc(
            "=XLOOKUP(2,A1:A3,B1:B3,\"missing\",0,-2)",
            &unsorted_descending
        ),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=XMATCH(2,A1:A3,0,-2)", &unsorted_descending),
        Variant::Error(ExcelError::NA)
    );
}

#[test]
fn test_subtotal() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=SUBTOTAL(9,A1:A3)", &c), Variant::Integer(60));
    assert_eq!(calc("=SUBTOTAL(1,A1:A3)", &c), Variant::Float(20.0));
    assert_eq!(calc("=SUBTOTAL(109,A1:A3)", &c), Variant::Integer(60));
    assert!(matches!(
        calc("=SUBTOTAL(7,A1:A3)", &c),
        Variant::Float(value) if (value - 10.0).abs() < 1e-12
    ));
    assert!(matches!(
        calc("=SUBTOTAL(108,A1:A3)", &c),
        Variant::Float(value) if (value - (200.0_f64 / 3.0).sqrt()).abs() < 1e-12
    ));
    assert!(matches!(
        calc("=SUBTOTAL(10,A1:A3)", &c),
        Variant::Float(value) if (value - 100.0).abs() < 1e-12
    ));
    assert!(matches!(
        calc("=SUBTOTAL(111,A1:A3)", &c),
        Variant::Float(value) if (value - (200.0 / 3.0)).abs() < 1e-12
    ));
}

#[test]
fn test_subtotal_ignores_nested_aggregates_and_propagates_errors() {
    let mut nested = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(30)),
        ((3, 1), Variant::Integer(5)),
    ]);
    nested.insert(
        (2, 1),
        CellContent {
            formula: Some("=AGGREGATE(9,4,B1:B2)".into()),
            value: Variant::Integer(30),
        },
    );
    assert_eq!(calc("=SUBTOTAL(9,A1:A3)", &nested), Variant::Integer(15));
    assert_eq!(calc("=SUBTOTAL(3,A1:A3)", &nested), Variant::Integer(2));

    let errors = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Error(ExcelError::Value)),
        ((3, 1), Variant::Integer(5)),
    ]);
    assert_eq!(
        calc("=SUBTOTAL(9,A1:A3)", &errors),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_concat() {
    let c = CellMap::new();
    assert_eq!(
        calc("=CONCAT(\"Hello\",\" \",\"World\")", &c),
        Variant::Str("Hello World".into())
    );
}

// ── Error variants ────────────────────────────────────────────────────────

#[test]
fn test_div_zero_stored() {
    let c = CellMap::new();
    assert_eq!(calc("=1/0", &c), Variant::Error(ExcelError::DivZero));
}

#[test]
fn test_iferror_with_error_variant() {
    let c = CellMap::new();
    assert_eq!(calc("=IFERROR(1/0,99)", &c), Variant::Integer(99));
    assert_eq!(calc("=IFERROR(10,99)", &c), Variant::Integer(10));
}

#[test]
fn test_iserror_div_zero() {
    let c = CellMap::new();
    assert_eq!(calc("=ISERROR(1/0)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISERROR(1)", &c), Variant::Boolean(false));
}

#[test]
fn test_isna_vlookup() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("one".into())),
    ]);
    assert_eq!(
        calc("=ISNA(VLOOKUP(99,A1:B1,2,FALSE))", &c),
        Variant::Boolean(true)
    );
    assert_eq!(
        calc("=ISNA(VLOOKUP(1,A1:B1,2,FALSE))", &c),
        Variant::Boolean(false)
    );
}

#[test]
fn test_error_propagates_through_arithmetic() {
    let c = CellMap::new();
    // Error propagates: 1/0 + 5 → #DIV/0!
    assert_eq!(calc("=1/0+5", &c), Variant::Error(ExcelError::DivZero));
}

#[test]
fn test_error_display() {
    use crate::vm::ExcelError;
    assert_eq!(ExcelError::DivZero.as_str(), "#DIV/0!");
    assert_eq!(ExcelError::NA.as_str(), "#N/A");
    assert_eq!(ExcelError::Value.as_str(), "#VALUE!");
}

// ── Date variant ─────────────────────────────────────────────────────────

#[test]
fn test_date_variant() {
    let c = CellMap::new();
    assert_eq!(calc("=DATE(2000,1,1)", &c), Variant::Date(36526));
}

#[test]
fn test_date_display() {
    assert_eq!(Variant::Date(36526).to_string(), "2000-01-01");
}

#[test]
fn test_text_date_format() {
    let c = CellMap::new();
    assert_eq!(
        calc("=TEXT(DATE(2000,6,15),\"YYYY/MM/DD\")", &c),
        Variant::Str("2000/06/15".into())
    );
    assert_eq!(
        calc("=TEXT(DATE(2000,6,15),\"MM-DD-YYYY\")", &c),
        Variant::Str("06-15-2000".into())
    );
}

#[test]
fn test_year_month_day_on_date_variant() {
    let c = CellMap::new();
    assert_eq!(calc("=YEAR(DATE(2000,6,15))", &c), Variant::Integer(2000));
    assert_eq!(calc("=MONTH(DATE(2000,6,15))", &c), Variant::Integer(6));
    assert_eq!(calc("=DAY(DATE(2000,6,15))", &c), Variant::Integer(15));
}

#[test]
fn test_fictitious_1900_leap_day() {
    // Excel (checked on Excel for Mac 16.108): serial 60 is 1900-02-29.
    let c = CellMap::new();
    assert_eq!(calc("=DATE(1900,2,29)", &c), Variant::Date(60));
    assert_eq!(calc("=DATE(1900,2,28)", &c), Variant::Date(59));
    assert_eq!(calc("=DATE(1900,3,1)", &c), Variant::Date(61));
    assert_eq!(date_to_serial(1900, 2, 29), 60);
    assert_eq!(date_to_serial(1900, 3, 1), 61);
    assert_eq!(calc("=DAY(60)", &c), Variant::Integer(29));
    assert_eq!(calc("=MONTH(60)", &c), Variant::Integer(2));
    assert_eq!(calc("=DAY(61)", &c), Variant::Integer(1));
    assert_eq!(calc("=MONTH(61)", &c), Variant::Integer(3));
}

#[test]
fn test_match_na_when_not_found() {
    let c = cells_from(&[((1, 1), Variant::Integer(1)), ((2, 1), Variant::Integer(2))]);
    assert_eq!(
        calc("=MATCH(99,A1:A2,0)", &c),
        Variant::Error(ExcelError::NA)
    );
}

#[test]
fn test_averageif() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Integer(10)),
        ((2, 1), Variant::Str("b".into())),
        ((2, 2), Variant::Integer(20)),
        ((3, 1), Variant::Str("a".into())),
        ((3, 2), Variant::Integer(30)),
    ]);
    assert_eq!(
        calc("=AVERAGEIF(A1:A3,\"a\",B1:B3)", &c),
        Variant::Float(20.0)
    );
    let with_error = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Error(ExcelError::Value)),
    ]);
    assert_eq!(
        calc("=AVERAGEIF(A1:A1,\"a\",B1:B1)", &with_error),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
// 3.14 here is an arbitrary decimal test value for TRUNC/MOD, not an approximation of π.
#[allow(clippy::approx_constant)]
fn test_int_trunc_mod() {
    let c = CellMap::new();
    assert_eq!(calc("=INT(3.9)", &c), Variant::Integer(3));
    assert_eq!(calc("=INT(-3.1)", &c), Variant::Integer(-4));
    assert_eq!(calc("=TRUNC(3.9)", &c), Variant::Integer(3));
    assert_eq!(calc("=TRUNC(-3.9)", &c), Variant::Integer(-3));
    assert_eq!(calc("=TRUNC(3.14159,2)", &c), Variant::Float(3.14));
    assert_eq!(calc("=MOD(10,3)", &c), Variant::Integer(1));
    assert_eq!(calc("=MOD(-10,3)", &c), Variant::Integer(2));
}

#[test]
fn test_large_small() {
    let c2 = cells_from(&[
        ((1, 1), Variant::Integer(5)),
        ((2, 1), Variant::Integer(1)),
        ((3, 1), Variant::Integer(3)),
    ]);
    assert_eq!(calc("=LARGE(A1:A3,1)", &c2), Variant::Integer(5));
    assert_eq!(calc("=LARGE(A1:A3,2)", &c2), Variant::Integer(3));
    assert_eq!(calc("=SMALL(A1:A3,1)", &c2), Variant::Integer(1));
    assert_eq!(calc("=SMALL(A1:A3,2)", &c2), Variant::Integer(3));
}

#[test]
fn test_sumproduct() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(2)),
        ((1, 2), Variant::Integer(3)),
        ((2, 1), Variant::Integer(4)),
        ((2, 2), Variant::Integer(5)),
    ]);
    // SUMPRODUCT(A1:A2, B1:B2) = 2*3 + 4*5 = 26
    assert_eq!(calc("=SUMPRODUCT(A1:A2,B1:B2)", &c), Variant::Integer(26));
}

#[test]
fn test_percentile() {
    let c2 = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((4, 1), Variant::Integer(4)),
        ((5, 1), Variant::Integer(5)),
    ]);
    assert_eq!(calc("=PERCENTILE(A1:A5,0.5)", &c2), Variant::Integer(3));
    let _ = c2;
}

#[test]
fn test_maxifs_minifs() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Integer(10)),
        ((2, 1), Variant::Str("b".into())),
        ((2, 2), Variant::Integer(20)),
        ((3, 1), Variant::Str("a".into())),
        ((3, 2), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=MAXIFS(B1:B3,A1:A3,\"a\")", &c), Variant::Integer(30));
    assert_eq!(calc("=MINIFS(B1:B3,A1:A3,\"a\")", &c), Variant::Integer(10));
    let with_error = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Error(ExcelError::Ref)),
    ]);
    assert_eq!(
        calc("=MAXIFS(B1:B1,A1:A1,\"a\")", &with_error),
        Variant::Error(ExcelError::Ref)
    );
    assert_eq!(
        calc("=MINIFS(B1:B1,A1:A1,\"a\")", &with_error),
        Variant::Error(ExcelError::Ref)
    );
}

#[test]
fn test_rand_randbetween() {
    let c = CellMap::new();
    if let Variant::Float(v) = calc("=RAND()", &c) {
        assert!((0.0..1.0).contains(&v));
    } else {
        panic!("RAND should return Float");
    }
    if let Variant::Integer(v) = calc("=RANDBETWEEN(1,10)", &c) {
        assert!((1..=10).contains(&v));
    } else {
        panic!("RANDBETWEEN should return Integer");
    }
}

#[test]
fn test_string_upper_lower_proper_trim() {
    let c = CellMap::new();
    assert_eq!(calc("=UPPER(\"hello\")", &c), Variant::Str("HELLO".into()));
    assert_eq!(calc("=LOWER(\"HELLO\")", &c), Variant::Str("hello".into()));
    // One letter in, one letter out, as in Excel: ß stays ß, İ becomes i.
    assert_eq!(
        calc("=UPPER(\"straße őrült\")", &c),
        Variant::Str("STRAßE ŐRÜLT".into())
    );
    assert_eq!(
        calc("=LOWER(\"İSTANBUL ŐR\")", &c),
        Variant::Str("istanbul őr".into())
    );
    assert_eq!(
        calc("=PROPER(\"hello world\")", &c),
        Variant::Str("Hello World".into())
    );
    assert_eq!(
        calc("=TRIM(\"  hello   world  \")", &c),
        Variant::Str("hello world".into())
    );
}

#[test]
fn test_unicode_functions_are_not_legacy_aliases() {
    let c = CellMap::new();
    assert_eq!(calc("=UNICHAR(128512)", &c), Variant::Str("😀".into()));
    assert_eq!(calc("=UNICODE(\"😀ok\")", &c), Variant::Integer(128512));
    assert_eq!(calc("=UNICHAR(0)", &c), Variant::Error(ExcelError::Value));
    assert_eq!(
        calc("=UNICHAR(55296)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=UNICODE(\"\")", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=UNICHAR(65.5)", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_substitute_replace() {
    let c = CellMap::new();
    assert_eq!(
        calc("=SUBSTITUTE(\"aabbaa\",\"a\",\"x\")", &c),
        Variant::Str("xxbbxx".into())
    );
    assert_eq!(
        calc("=SUBSTITUTE(\"aabbaa\",\"a\",\"x\",2)", &c),
        Variant::Str("axbbaa".into())
    );
    assert_eq!(
        calc("=REPLACE(\"Hello\",1,2,\"ZZ\")", &c),
        Variant::Str("ZZllo".into())
    );
}

#[test]
fn test_find_search() {
    let c = CellMap::new();
    assert_eq!(calc("=FIND(\"lo\",\"Hello\")", &c), Variant::Integer(4));
    assert_eq!(calc("=SEARCH(\"LO\",\"Hello\")", &c), Variant::Integer(4));
    assert_eq!(calc("=SEARCH(\"h*o\",\"Hello\")", &c), Variant::Integer(1));
    assert_eq!(calc("=FINDB(\"a\",\"あa\")", &c), Variant::Integer(3));
    assert_eq!(calc("=SEARCHB(\"A\",\"あa\")", &c), Variant::Integer(3));
    assert_eq!(
        calc("=REPLACEB(\"あいう\",3,2,\"X\")", &c),
        Variant::Str("あXう".into())
    );
}

#[test]
fn test_find_with_an_empty_search_string_does_not_panic() {
    // Regression: fuzz corpus found `FIND("","...")` panicked on
    // `.windows(0)` ("window size must be non-zero"). Real Excel
    // matches trivially at the start position -- same convention
    // VBA InStr already uses (src/vm/mod.rs).
    let c = CellMap::new();
    assert_eq!(calc("=FIND(\"\",\"abc\")", &c), Variant::Integer(1));
    assert_eq!(calc("=FIND(\"\",\"abc\",3)", &c), Variant::Integer(3));
}

#[test]
fn test_find_with_a_start_beyond_the_haystack_errors_instead_of_panicking() {
    let c = CellMap::new();
    assert!(evaluate(&fparse("=FIND(\"a\",\"abc\",10)").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=FIND(\"\",\"abc\",10)").unwrap(), &c).is_err());
}

#[test]
fn test_find_reproduces_the_exact_fuzz_crash_input() {
    // The exact bytes fuzz/fuzz_targets/fuzz_formula_eval.rs's corpus found:
    // "FIND(v0\t\t,D)" -- an unquoted bare name `v0` (unresolved, evaluates
    // to Variant::Empty -> to_str -> "") as the search string. Reproduced
    // with that fuzz target's own 5x5 (r*c) cell setup, not this module's
    // usual empty-map `c`, so this is a faithful reproduction, not just a
    // simplified equivalent. Verified (by temporarily reverting the fix)
    // that this test and the two above actually fail without it.
    let raw = std::str::from_utf8(&[70, 73, 78, 68, 40, 118, 48, 9, 9, 44, 68, 41]).unwrap();
    assert_eq!(raw, "FIND(v0\t\t,D)");
    let mut cells: CellMap = CellMap::new();
    for r in 1u32..=5 {
        for col in 1u32..=5 {
            cells.insert(
                (r, col),
                CellContent {
                    formula: None,
                    value: Variant::Integer((r * col) as i64),
                },
            );
        }
    }
    let expr = fparse(raw).unwrap();
    let _ = evaluate(&expr, &cells); // must not panic; result value not asserted
}

#[test]
fn test_textjoin() {
    let c = CellMap::new();
    assert_eq!(
        calc("=TEXTJOIN(\"-\",TRUE,\"a\",\"\",\"b\")", &c),
        Variant::Str("a-b".into())
    );
    assert_eq!(
        calc("=TEXTJOIN(\"-\",FALSE,\"a\",\"\",\"b\")", &c),
        Variant::Str("a--b".into())
    );
}

#[test]
fn test_char_code() {
    let c = CellMap::new();
    assert_eq!(calc("=CHAR(65)", &c), Variant::Str("A".into()));
    assert_eq!(calc("=CODE(\"A\")", &c), Variant::Integer(65));
    assert_eq!(calc("=UNICHAR(9786)", &c), Variant::Str("☺".into()));
    assert_eq!(calc("=UNICODE(\"☺\")", &c), Variant::Integer(9786));
}

#[test]
fn test_exact() {
    let c = CellMap::new();
    assert_eq!(
        calc("=EXACT(\"Hello\",\"Hello\")", &c),
        Variant::Boolean(true)
    );
    assert_eq!(
        calc("=EXACT(\"Hello\",\"hello\")", &c),
        Variant::Boolean(false)
    );
}

#[test]
// 3.14 is an arbitrary decimal test value for VALUE()'s string-to-number parsing, not π.
#[allow(clippy::approx_constant)]
fn test_value() {
    let c = CellMap::new();
    assert_eq!(calc("=VALUE(\"42\")", &c), Variant::Integer(42));
    assert_eq!(calc("=VALUE(\"3.14\")", &c), Variant::Float(3.14));
}

#[test]
fn test_euroconvert() {
    let c = CellMap::new();
    assert_eq!(
        calc("=EUROCONVERT(1.2,\"DEM\",\"EUR\")", &c),
        Variant::Float(0.61)
    );
    assert!(matches!(
        calc("=EUROCONVERT(1,\"FRF\",\"DEM\",TRUE,3)", &c),
        Variant::Float(value) if (value - 0.29728616).abs() < 1e-12
    ));
    assert_eq!(
        calc("=EUROCONVERT(7,\"EUR\",\"EUR\")", &c),
        Variant::Integer(7)
    );
    assert_eq!(
        calc("=EUROCONVERT(1,\"EUR\",\"DEM\",FALSE,2)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=EUROCONVERT(1,\"JPY\",\"EUR\")", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_asc_jis() {
    let c = CellMap::new();
    // Full-width A (U+FF21) → half-width A
    assert_eq!(calc("=ASC(\"Ａ\")", &c), Variant::Str("A".into()));
    // Half-width A → full-width A
    assert_eq!(calc("=JIS(\"A\")", &c), Variant::Str("Ａ".into()));
    assert_eq!(calc("=DBCS(\"A\")", &c), Variant::Str("Ａ".into()));
}

#[test]
fn test_year_month_day_weekday() {
    let c = CellMap::new();
    // DATE(2000,6,15) = June 15 2000
    assert_eq!(calc("=YEAR(DATE(2000,6,15))", &c), Variant::Integer(2000));
    assert_eq!(calc("=MONTH(DATE(2000,6,15))", &c), Variant::Integer(6));
    assert_eq!(calc("=DAY(DATE(2000,6,15))", &c), Variant::Integer(15));
    // June 15 2000 was a Thursday; WEEKDAY type=2: Mon=1,...Thu=4
    assert_eq!(calc("=WEEKDAY(DATE(2000,6,15),2)", &c), Variant::Integer(4));
    // The 11–17 forms select Monday through Sunday as the first day.
    // June 15 2000 was Thursday, so the results are 4, 3, 2, 1, 7, 6, 5.
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),11)", &c),
        Variant::Integer(4)
    );
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),12)", &c),
        Variant::Integer(3)
    );
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),13)", &c),
        Variant::Integer(2)
    );
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),14)", &c),
        Variant::Integer(1)
    );
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),15)", &c),
        Variant::Integer(7)
    );
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),16)", &c),
        Variant::Integer(6)
    );
    assert_eq!(
        calc("=WEEKDAY(DATE(2000,6,15),17)", &c),
        Variant::Integer(5)
    );
    assert!(evaluate(&fparse("=WEEKDAY(DATE(2000,6,15),2.5)").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=WEEKNUM(DATE(2000,6,15),2.5)").unwrap(), &c).is_err());
}

#[test]
fn test_days_edate() {
    let c = CellMap::new();
    assert_eq!(
        calc("=DAYS(DATE(2000,2,1),DATE(2000,1,1))", &c),
        Variant::Integer(31)
    );
    // EDATE(Jan 31 2000, 1) = Feb 29 2000 (leap year, clamped)
    assert_eq!(
        calc("=EDATE(DATE(2000,1,31),1)", &c),
        Variant::Date(date_to_serial(2000, 2, 29))
    );
}

#[test]
fn test_datedif() {
    let c = CellMap::new();
    let s = calc("=DATEDIF(DATE(2000,1,1),DATE(2001,6,15),\"Y\")", &c);
    assert_eq!(s, Variant::Integer(1));
    let m = calc("=DATEDIF(DATE(2000,1,1),DATE(2000,3,1),\"M\")", &c);
    assert_eq!(m, Variant::Integer(2));
    let d = calc("=DATEDIF(DATE(2000,1,1),DATE(2000,1,10),\"D\")", &c);
    assert_eq!(d, Variant::Integer(9));
}

#[test]
fn test_datevalue_timevalue() {
    let c = CellMap::new();
    assert_eq!(calc("=DATEVALUE(\"2000/01/01\")", &c), Variant::Date(36526));
    assert_eq!(calc("=DATEVALUE(\"2000-01-01\")", &c), Variant::Date(36526));
    assert_eq!(
        calc("=DATEVALUE(\"2000-01-01T12:30:00\")", &c),
        Variant::Date(36526)
    );
    assert_eq!(calc("=DATEVALUE(\"2000.01.01\")", &c), Variant::Date(36526));
    assert_eq!(
        calc("=DATEVALUE(\"January 1, 2000\")", &c),
        Variant::Date(36526)
    );
    assert_eq!(calc("=DATEVALUE(\"1 Jan 2000\")", &c), Variant::Date(36526));
    assert_eq!(
        calc("=DATEVALUE(\"2020-02-31\")", &c),
        Variant::Error(ExcelError::Value)
    );
    if let Variant::Float(v) = calc("=TIMEVALUE(\"12:00:00\")", &c) {
        assert!((v - 0.5).abs() < 1e-9);
    } else {
        panic!("TIMEVALUE should return Float");
    }
    if let Variant::Float(v) = calc("=TIMEVALUE(\"12:30 PM\")", &c) {
        assert!((v - 0.5208333333333334).abs() < 1e-9);
    } else {
        panic!("TIMEVALUE should accept PM notation");
    }
    if let Variant::Float(v) = calc("=TIMEVALUE(\"12:30 AM\")", &c) {
        assert!((v - 0.020833333333333332).abs() < 1e-9);
    } else {
        panic!("TIMEVALUE should accept AM notation");
    }
    // Hours past a day wrap around, as in Excel.
    assert_eq!(calc("=TIMEVALUE(\"24:00\")", &c), Variant::Float(0.0));
}

#[test]
fn test_time_hour_minute_second() {
    let c = CellMap::new();
    if let Variant::Float(v) = calc("=TIME(12,30,0)", &c) {
        assert!((v - 0.520833).abs() < 1e-5);
    }
    assert_eq!(calc("=HOUR(TIME(12,30,45))", &c), Variant::Integer(12));
    assert_eq!(calc("=MINUTE(TIME(12,30,45))", &c), Variant::Integer(30));
    assert_eq!(calc("=SECOND(TIME(12,30,45))", &c), Variant::Integer(45));
}

#[test]
fn test_networkdays_intl() {
    let c = CellMap::new();
    // Mon Jan 3 2000 to Fri Jan 7 2000, default weekend (Sat+Sun) = 5
    assert_eq!(
        calc("=NETWORKDAYS.INTL(36528,36532,1)", &c),
        Variant::Integer(5)
    );
    // same range, weekend = Mon only (code 12): 4 days (Tue-Fri)
    assert_eq!(
        calc("=NETWORKDAYS.INTL(36528,36532,12)", &c),
        Variant::Integer(4)
    );
    assert_eq!(
        calc("=NETWORKDAYS.INTL(36528,36532,\"0000011\")", &c),
        Variant::Integer(5)
    );
}

#[test]
fn workbook_payment_and_calendar_boundaries_match_excel() {
    let cells = CellMap::new();
    for (formula, expected) in [
        ("=CUMIPMT(0.01,24,5000,1,12,1)", -419.2932846433041),
        ("=CUMPRINC(0.01,24,5000,1,24,1)", -5000.0),
        ("=CUMPRINC(0.01,24,5000,5,12,1)", -1582.431977685212),
        ("=CUMIPMT(0.01,24,5000,1.5,2.5,0)", -48.146326388837),
        ("=CUMIPMT(0.01,24,5000,1.1,1.9,0)", 0.0),
    ] {
        let value = calc(formula, &cells);
        assert!(
            matches!(value, Variant::Float(n) if (n - expected).abs() < 1e-9),
            "{formula}: {value:?}"
        );
    }
    assert_eq!(
        calc("=CUMIPMT(0,24,5000,1,2,0)", &cells),
        Variant::Error(ExcelError::Num)
    );
    assert_eq!(calc("=FACTDOUBLE(-1)", &cells), Variant::Integer(1));
    assert_eq!(
        calc("=FACTDOUBLE(-1.99)", &cells),
        Variant::Error(ExcelError::Num)
    );
    assert_eq!(
        calc(
            r#"=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,2,1),"1111111")"#,
            &cells
        ),
        Variant::Integer(0)
    );
    assert_eq!(
        calc(r#"=WORKDAY.INTL(DATE(2024,1,1),1,"1111111")"#, &cells),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_workday_intl() {
    let c = CellMap::new();
    // 5 workdays after Mon Jan 3 2000 (serial 36528) = Fri Jan 7 2000 (36532)? no, it's Mon Jan 10 (36535)
    // Actually: Jan 3+1=Tue4, +2=Wed5, +3=Thu6, +4=Fri7, +5=Mon10 = 36535
    assert_eq!(calc("=WORKDAY.INTL(36528,5,1)", &c), Variant::Date(36535));
    assert_eq!(
        calc("=WORKDAY.INTL(36528,5,\"0000011\")", &c),
        Variant::Date(36535)
    );
}

#[test]
fn test_switch() {
    let c = CellMap::new();
    assert_eq!(
        calc("=SWITCH(2,1,\"one\",2,\"two\",3,\"three\")", &c),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=SWITCH(99,1,\"one\",\"default\")", &c),
        Variant::Str("default".into())
    );
    assert_eq!(
        calc("=SWITCH(CHOOSE(SEQUENCE(2),1,2),1,\"one\",2,\"two\")", &c),
        Variant::Array(vec![Variant::Str("one".into()), Variant::Str("two".into())].into())
    );
    assert_eq!(
        calc("=SWITCH(CHOOSE(SEQUENCE(2),1,3),1,\"one\",\"other\")", &c),
        Variant::Array(vec![Variant::Str("one".into()), Variant::Str("other".into())].into())
    );
    assert_eq!(
        calc("=SWITCH(CHOOSE(SEQUENCE(2),1,3),1,\"one\")", &c),
        Variant::Array(vec![Variant::Str("one".into()), Variant::Error(ExcelError::NA)].into())
    );
}

#[test]
fn test_if_broadcasts_array_conditions_and_branches() {
    let c = CellMap::new();
    assert_eq!(
        calc("=IF(CHOOSE(SEQUENCE(2),TRUE,FALSE),\"Y\",\"N\")", &c),
        Variant::Array(vec![Variant::Str("Y".into()), Variant::Str("N".into())].into())
    );
    assert_eq!(
        calc("=IF(CHOOSE(SEQUENCE(2),TRUE,FALSE),SEQUENCE(2),0)", &c),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(0)].into())
    );
    assert_eq!(
        calc("=IF(CHOOSE(SEQUENCE(3),TRUE,FALSE),1,2)", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_xor() {
    let c = CellMap::new();
    assert_eq!(calc("=XOR(TRUE,FALSE)", &c), Variant::Boolean(true));
    assert_eq!(calc("=XOR(TRUE,TRUE)", &c), Variant::Boolean(false));
    assert_eq!(calc("=XOR(TRUE,TRUE,TRUE)", &c), Variant::Boolean(true));
    assert_eq!(
        calc("=XOR(TRUE,1/0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_choose_column() {
    let c = CellMap::new();
    assert_eq!(
        calc("=CHOOSE(2,\"a\",\"b\",\"c\")", &c),
        Variant::Str("b".into())
    );
    let range = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
    ]);
    assert_eq!(
        calc("=CHOOSE(1,A1:A2,\"unused\")", &range),
        Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into())
    );
    assert_eq!(
        calc("=CHOOSE(SEQUENCE(2),10,20)", &c),
        Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into())
    );
    assert_eq!(
        calc("=CHOOSE(SEQUENCE(3),10,20)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(calc("=COLUMN(C1)", &c), Variant::Integer(3));
    assert_eq!(calc("=COLUMN()", &c), Variant::Integer(1));
    assert_eq!(calc("=COLUMNS(B3:C7)", &c), Variant::Integer(2));
    assert_eq!(calc("=COLUMNS(B3)", &c), Variant::Integer(1));
    assert_eq!(calc("=COLUMNS(SEQUENCE(2,3))", &c), Variant::Integer(3));
    assert_eq!(calc("=COLUMNS(TRANSPOSE(B3:C7))", &c), Variant::Integer(5));
}

#[test]
fn test_lookup_xmatch() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((1, 2), Variant::Str("one".into())),
        ((2, 2), Variant::Str("two".into())),
        ((3, 2), Variant::Str("three".into())),
    ]);
    assert_eq!(
        calc("=LOOKUP(2,A1:A3,B1:B3)", &c),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=LOOKUP(2,A1:A3,B1:B2)", &c),
        Variant::Error(ExcelError::Value)
    );
    // The result vector may run across while the lookup vector runs down.
    assert_eq!(
        calc("=LOOKUP(1,A1:A3,B1:D1)", &c),
        Variant::Str("one".into())
    );
    assert_eq!(calc("=XMATCH(2,A1:A3,0)", &c), Variant::Integer(2));
    assert_eq!(calc("=XMATCH(2,A1:A3)", &c), Variant::Integer(2));
    assert_eq!(calc("=XMATCH(\"t*\",B1:B3,2)", &c), Variant::Integer(2));
    assert_eq!(calc("=XMATCH(2,A1:A3,0,2)", &c), Variant::Integer(2));
    assert_eq!(calc("=XMATCH(4,A1:A3,-1,2)", &c), Variant::Integer(3));
    assert_eq!(
        calc("=XMATCH(2,A1:A3,0.5)", &c),
        Variant::Error(ExcelError::Value)
    );

    let unsorted = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(3)),
        ((3, 1), Variant::Integer(2)),
    ]);
    assert_eq!(calc("=LOOKUP(2,A1:A3,B1:B3)", &unsorted), Variant::Empty);

    let errored = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Error(ExcelError::DivZero)),
    ]);
    assert_eq!(calc("=LOOKUP(2,A1:A2)", &errored), Variant::Integer(1));

    let matrix = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(2)),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=XMATCH(2,A1:B2,0)", &matrix),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_is_functions() {
    let c = CellMap::new();
    assert_eq!(calc("=ISBLANK(\"\")", &c), Variant::Boolean(false));
    assert_eq!(calc("=ISERROR(1/0)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISERROR(1)", &c), Variant::Boolean(false));
    assert_eq!(calc("=ISNUMBER(42)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISNUMBER(\"x\")", &c), Variant::Boolean(false));
    assert_eq!(calc("=ISTEXT(\"a\")", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISLOGICAL(TRUE)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISNONTEXT(42)", &c), Variant::Boolean(true));
    assert_eq!(calc("=ISNA(1)", &c), Variant::Boolean(false));
    assert_eq!(calc("=AREAS(A1)", &c), Variant::Integer(1));
    assert_eq!(calc("=AREAS(A1:B2)", &c), Variant::Integer(1));
    assert_eq!(calc("=AREAS(1+2)", &c), Variant::Error(ExcelError::Value));
    assert_eq!(
        calc("=INFO(\"release\")", &c),
        Variant::Str(env!("CARGO_PKG_VERSION").into())
    );
    assert_eq!(
        calc("=INFO(\"recalc\")", &c),
        Variant::Str("Automatic".into())
    );
    assert_eq!(
        calc("=INFO(\"memused\")", &c),
        Variant::Error(ExcelError::NA)
    );
}

#[test]
fn test_aggregate() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((3, 1), Variant::Integer(30)),
    ]);
    assert_eq!(calc("=AGGREGATE(9,0,A1:A3)", &c), Variant::Integer(60));
    assert_eq!(calc("=AGGREGATE(1,0,A1:A3)", &c), Variant::Float(20.0));
    assert_eq!(calc("=AGGREGATE(4,0,A1:A3)", &c), Variant::Integer(30));
    assert_eq!(calc("=AGGREGATE(12,0,A1:A3)", &c), Variant::Integer(20));
    assert_eq!(calc("=AGGREGATE(14,0,A1:A3,2)", &c), Variant::Integer(20));
    assert_eq!(calc("=AGGREGATE(15,0,A1:A3,2)", &c), Variant::Integer(20));
    assert!(matches!(
        calc("=AGGREGATE(7,0,A1:A3)", &c),
        Variant::Float(value) if (value - 10.0).abs() < 1e-12
    ));
    assert!(matches!(
        calc("=AGGREGATE(8,0,A1:A3)", &c),
        Variant::Float(value) if (value - (200.0_f64 / 3.0).sqrt()).abs() < 1e-12
    ));
    // no value repeats: no mode, as MODE.SNGL
    assert_eq!(
        calc("=AGGREGATE(13,0,A1:A3)", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(calc("=AGGREGATE(17,0,A1:A3,2)", &c), Variant::Integer(20));
    assert_eq!(calc("=AGGREGATE(18,0,A1:A3,0.5)", &c), Variant::Integer(20));
    assert_eq!(calc("=AGGREGATE(20,0,A1:A3,20)", &c), Variant::Float(0.5));
    assert_eq!(calc("=AGGREGATE(21,0,A1:A3,20)", &c), Variant::Float(0.5));
}

#[test]
fn test_aggregate_options_filter_nested_and_errors() {
    let mut nested = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(30)),
        ((3, 1), Variant::Integer(5)),
    ]);
    nested.insert(
        (2, 1),
        CellContent {
            formula: Some("=SUBTOTAL(9,B1:B2)".into()),
            value: Variant::Integer(30),
        },
    );
    // Option 0 ignores a nested SUBTOTAL; option 4 includes it.
    assert_eq!(calc("=AGGREGATE(9,0,A1:A3)", &nested), Variant::Integer(15));
    assert_eq!(calc("=AGGREGATE(9,4,A1:A3)", &nested), Variant::Integer(45));

    let errors = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Error(ExcelError::DivZero)),
        ((3, 1), Variant::Integer(5)),
    ]);
    assert_eq!(
        calc("=AGGREGATE(9,0,A1:A3)", &errors),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(calc("=AGGREGATE(9,6,A1:A3)", &errors), Variant::Integer(15));
    assert_eq!(
        calc("=AGGREGATE(9,1.5,A1:A3)", &errors),
        Variant::Error(ExcelError::Value)
    );
}

// ── Phase 10: numerical functions ─────────────────────────────────────────

fn approx(v: Variant, expected: f64) {
    let f = match v {
        Variant::Float(f) => f,
        Variant::Integer(n) => n as f64,
        _ => panic!("not numeric"),
    };
    assert!(
        (f - expected).abs() < 1e-9,
        "expected {}, got {}",
        expected,
        f
    );
}

#[test]
fn test_stdev_var() {
    let c = CellMap::new();
    // [2,4,4,4,5,5,7,9]: mean=5, sum_sq_dev=32
    // sample stdev = sqrt(32/7) ≈ 2.138
    approx(calc("=STDEV(2,4,4,4,5,5,7,9)", &c), (32.0f64 / 7.0).sqrt());
    approx(
        calc("=STDEV.S(2,4,4,4,5,5,7,9)", &c),
        (32.0f64 / 7.0).sqrt(),
    );
    // population stdev = sqrt(32/8) = 2.0
    approx(calc("=STDEVP(2,4,4,4,5,5,7,9)", &c), 2.0);
    approx(calc("=STDEV.P(2,4,4,4,5,5,7,9)", &c), 2.0);
    // VAR: sample=32/7, population=32/8=4
    approx(calc("=VAR(2,4,4,4,5,5,7,9)", &c), 32.0 / 7.0);
    approx(calc("=VARP(2,4,4,4,5,5,7,9)", &c), 4.0);
    approx(calc("=STDEV.S(SEQUENCE(3))", &c), 1.0);
    approx(calc("=VAR.S(SEQUENCE(3))", &c), 1.0);
    approx(calc("=STDEV.P(SEQUENCE(3))", &c), (2.0_f64 / 3.0).sqrt());
}

#[test]
fn text_and_numeric_boundaries_match_excel() {
    let cells = cells_from(&[
        ((1, 1), Variant::Integer(5)),
        ((2, 1), Variant::Integer(7)),
        ((3, 1), Variant::Integer(9)),
        ((1, 2), Variant::Integer(6)),
        ((2, 2), Variant::Integer(6)),
        ((3, 2), Variant::Integer(9)),
        ((1, 3), Variant::Integer(0)),
        ((2, 3), Variant::Integer(6)),
        ((3, 3), Variant::Integer(9)),
    ]);
    let value = calc("=CHISQ.TEST(A1:A3,B1:B3)", &cells);
    assert!(matches!(value, Variant::Float(p) if (p - 0.846481724890614).abs() < 1e-12));
    let value = calc("=CHISQ.TEST({5,7,9},{6,6,9})", &cells);
    assert!(matches!(value, Variant::Float(p) if (p - 0.846481724890614).abs() < 1e-12));
    assert_eq!(
        calc("=CHISQ.TEST(A1,A1)", &cells),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=CHISQ.TEST(A1:A3,C1:C3)", &cells),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(
        calc(r#"=IMSEC("1.5")"#, &cells),
        Variant::Str("14.1368329029699".into())
    );
    let value = calc("=ASINH(-1E-9)", &cells);
    assert!(matches!(value, Variant::Float(x) if (x + 1.000_000_082_240_371e-9).abs() < 1e-20));
    assert_eq!(
        calc("=ASINH(1E160)", &cells),
        Variant::Error(ExcelError::Num)
    );

    for (end, expected) in [
        ("DATE(2020,1,1)", 307),
        ("DATE(2020,2,28)", 365),
        ("DATE(2021,2,28)", 365),
        ("DATE(2021,3,1)", 0),
        ("DATE(2021,3,28)", 27),
        ("DATE(2021,3,29)", 29),
        ("DATE(2021,6,30)", 122),
        ("DATE(2024,3,1)", 1),
    ] {
        let formula = format!(r#"=DATEDIF(DATE(2000,2,29),{end},"YD")"#);
        assert_eq!(
            calc(&formula, &cells),
            Variant::Integer(expected),
            "{formula}"
        );
    }
}

#[test]
fn test_floor_ceiling_mround() {
    let c = CellMap::new();
    assert_eq!(calc("=FLOOR(3.7,1)", &c), Variant::Integer(3));
    approx(calc("=FLOOR(3.7,0.5)", &c), 3.5);
    assert_eq!(calc("=CEILING(3.2,1)", &c), Variant::Integer(4));
    approx(calc("=CEILING(3.2,0.5)", &c), 3.5);
    assert_eq!(calc("=MROUND(10,3)", &c), Variant::Integer(9));
    assert_eq!(calc("=MROUND(11,3)", &c), Variant::Integer(12));
    approx(calc("=MROUND(1.4,0.5)", &c), 1.5);
    approx(calc("=MROUND(6.05,0.1)", &c), 6.0);
    approx(calc("=MROUND(7.05,0.1)", &c), 7.1);
    approx(calc("=MROUND(0.15,0.1)", &c), 0.2);
    approx(calc("=MROUND(1.15,0.1)", &c), 1.2);
    approx(calc("=MROUND(-1.15,-0.1)", &c), -1.2);
    approx(calc("=MROUND(3.15,0.1)", &c), 3.2);
    approx(calc("=MROUND(0.7,0.2)", &c), 0.8);
    approx(calc("=MROUND(1.1499999999999,0.1)", &c), 1.1);
    approx(calc("=MROUND(-7.05,-0.1)", &c), -7.1);
}

#[test]
// 3.14 is an arbitrary decimal test value for ABS(), not an approximation of π.
#[allow(clippy::approx_constant)]
fn test_math_functions() {
    let c = CellMap::new();
    assert_eq!(calc("=ABS(-5)", &c), Variant::Integer(5));
    approx(calc("=ABS(3.14)", &c), 3.14);
    assert_eq!(calc("=SQRT(9)", &c), Variant::Integer(3));
    approx(calc("=SQRT(2)", &c), 2f64.sqrt());
    approx(calc("=SQRTPI(4)", &c), (4.0 * std::f64::consts::PI).sqrt());
    assert_eq!(calc("=SQRTPI(-1)", &c), Variant::Error(ExcelError::Num));
    assert_eq!(calc("=POWER(2,10)", &c), Variant::Integer(1024));
    approx(calc("=EXP(0)", &c), 1.0);
    approx(calc("=EXP(1)", &c), std::f64::consts::E);
    approx(calc("=LOG(100)", &c), 2.0);
    approx(calc("=LOG(8,2)", &c), 3.0);
    approx(calc("=LOG10(1000)", &c), 3.0);
    approx(calc("=LN(1)", &c), 0.0);
}

#[test]
fn test_trig_functions() {
    let c = CellMap::new();
    let pi = std::f64::consts::PI;
    approx(calc("=PI()", &c), pi);
    approx(calc("=SIN(PI()/2)", &c), 1.0);
    approx(calc("=COS(0)", &c), 1.0);
    approx(calc("=TAN(0)", &c), 0.0);
    approx(calc("=DEGREES(PI())", &c), 180.0);
    approx(calc("=RADIANS(180)", &c), pi);
    approx(calc("=ATAN2(1,1)", &c), pi / 4.0);
    approx(calc("=ASIN(1)", &c), pi / 2.0);
    approx(calc("=ACOS(1)", &c), 0.0);
    approx(calc("=ATAN(1)", &c), pi / 4.0);
}

#[test]
fn test_countblank() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Empty),
        ((3, 1), Variant::Str("".into())),
    ]);
    assert_eq!(calc("=COUNTBLANK(A1:A3)", &c), Variant::Integer(2));
}

#[test]
fn test_address() {
    let c = CellMap::new();
    assert_eq!(calc("=ADDRESS(1,1)", &c), Variant::Str("$A$1".into()));
    assert_eq!(calc("=ADDRESS(2,3,4)", &c), Variant::Str("C2".into()));
    assert_eq!(calc("=ADDRESS(1,27)", &c), Variant::Str("$AA$1".into()));
}

#[test]
fn test_indirect() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    c.insert(
        (3, 2),
        CellContent {
            formula: None,
            value: Variant::Str("hello".into()),
        },
    );
    // INDIRECT("A1") → value at A1
    assert_eq!(calc("=INDIRECT(\"A1\")", &c), Variant::Integer(42));
    // INDIRECT("B3") → value at B3
    assert_eq!(calc("=INDIRECT(\"B3\")", &c), Variant::Str("hello".into()));
    // INDIRECT of empty cell → Empty
    assert_eq!(calc("=INDIRECT(\"C5\")", &c), Variant::Empty);
    // INDIRECT with range reference → bounded row-major array
    assert_eq!(
        calc("=INDIRECT(\"A1:B3\")", &c),
        Variant::Array(
            vec![
                Variant::Integer(42),
                Variant::Empty,
                Variant::Empty,
                Variant::Empty,
                Variant::Empty,
                Variant::Str("hello".into()),
            ]
            .into()
        )
    );
    assert_eq!(calc("=SUM(INDIRECT(\"A1:A1\"))", &c), Variant::Integer(42));
    assert_eq!(calc("=INDIRECT(\"R1C1\",FALSE)", &c), Variant::Integer(42));
}

#[test]
fn test_spill_sort() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    assert_eq!(
        calc("=SORT(A1:A3)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3)
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=SORT(A1:A3,1,-1)", &c),
        Variant::Array(
            vec![
                Variant::Integer(3),
                Variant::Integer(2),
                Variant::Integer(1)
            ]
            .into()
        )
    );
    c.extend([
        (
            (1, 2),
            CellContent {
                formula: None,
                value: Variant::Integer(2),
            },
        ),
        (
            (2, 2),
            CellContent {
                formula: None,
                value: Variant::Integer(1),
            },
        ),
        (
            (3, 2),
            CellContent {
                formula: None,
                value: Variant::Integer(1),
            },
        ),
        (
            (1, 3),
            CellContent {
                formula: None,
                value: Variant::Integer(20),
            },
        ),
        (
            (2, 3),
            CellContent {
                formula: None,
                value: Variant::Integer(30),
            },
        ),
        (
            (3, 3),
            CellContent {
                formula: None,
                value: Variant::Integer(10),
            },
        ),
    ]);
    assert_eq!(
        calc("=SORTBY(A1:A3,B1:B3,1,C1:C3,-1)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
            ]
            .into()
        )
    );
}

#[test]
fn test_spill_unique() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    assert_eq!(
        calc("=UNIQUE(A1:A4)", &c),
        Variant::Array(
            vec![
                Variant::Integer(2),
                Variant::Integer(1),
                Variant::Integer(3)
            ]
            .into()
        )
    );
}

#[test]
fn test_spill_sequence() {
    let c = CellMap::new();
    assert_eq!(
        calc("=SEQUENCE(4)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(4)
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=SEQUENCE(3,1,5,2)", &c),
        Variant::Array(
            vec![
                Variant::Integer(5),
                Variant::Integer(7),
                Variant::Integer(9)
            ]
            .into()
        )
    );
    assert_eq!(calc("=SINGLE(SEQUENCE(4))", &c), Variant::Integer(1));
    assert_eq!(calc("=SINGLE(42)", &c), Variant::Integer(42));
    assert!(evaluate(&fparse("=SEQUENCE(2.5)").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=SEQUENCE(0)").unwrap(), &c).is_err());
}

#[test]
fn test_spill_filter_range_condition() {
    // FILTER(A1:A4, B1:B4) — keep rows where B is truthy
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(20),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(30),
        },
    );
    c.insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(40),
        },
    );
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Boolean(true),
        },
    );
    c.insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Boolean(false),
        },
    );
    c.insert(
        (3, 2),
        CellContent {
            formula: None,
            value: Variant::Boolean(true),
        },
    );
    c.insert(
        (4, 2),
        CellContent {
            formula: None,
            value: Variant::Boolean(false),
        },
    );
    assert_eq!(
        calc("=FILTER(A1:A4, B1:B4)", &c),
        Variant::Array(vec![Variant::Integer(10), Variant::Integer(30)].into())
    );
}

#[test]
fn test_spill_filter_inline_comparison() {
    // FILTER(A1:A4, A1:A4>15)
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(20),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(30),
        },
    );
    c.insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(5),
        },
    );
    assert_eq!(
        calc("=FILTER(A1:A4, A1:A4>15)", &c),
        Variant::Array(vec![Variant::Integer(20), Variant::Integer(30)].into())
    );
    assert_eq!(
        calc("=FILTER(A1:A4, (A1:A4>15)*(A1:A4<30))", &c),
        Variant::Integer(20)
    );
    assert_eq!(
        calc("=FILTER(A1:A4, (A1:A4<10)+(A1:A4>25))", &c),
        Variant::Array(vec![Variant::Integer(30), Variant::Integer(5)].into())
    );
}

#[test]
fn test_spill_transpose() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (1, 3),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    // TRANSPOSE(A1:C1) — 1 row × 3 cols → 3 rows × 1 col (flat = same values)
    assert_eq!(
        calc("=TRANSPOSE(A1:C1)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3)
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=TRANSPOSE(SEQUENCE(2,3))", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(4),
                Variant::Integer(2),
                Variant::Integer(5),
                Variant::Integer(3),
                Variant::Integer(6),
            ]
            .into()
        )
    );
}

#[test]
fn test_let_basic() {
    let c = CellMap::new();
    // LET(x, 5, x+1) → 6
    assert_eq!(calc("=LET(x, 5, x+1)", &c), Variant::Integer(6));
    // LET(x, 3, y, 4, x*y) → 12
    assert_eq!(calc("=LET(x, 3, y, 4, x*y)", &c), Variant::Integer(12));
    // LET with string
    assert_eq!(calc("=LET(s, \"hello\", LEN(s))", &c), Variant::Integer(5));
}

#[test]
fn test_isomitted_tracks_missing_lambda_bindings() {
    let c = CellMap::new();
    let lambda = fparse("=LAMBDA(value,ISOMITTED(value))").unwrap();
    assert_eq!(
        call_lambda(&lambda, vec![], &c).unwrap(),
        Variant::Boolean(true)
    );
    assert_eq!(
        call_lambda(&lambda, vec![Variant::Empty], &c).unwrap(),
        Variant::Boolean(false)
    );
    assert_eq!(
        calc("=LAMBDA(value,ISOMITTED(value))()", &c),
        Variant::Boolean(true)
    );
    assert_eq!(
        calc("=LAMBDA(value,ISOMITTED(value))(\"\")", &c),
        Variant::Boolean(false)
    );
    assert_eq!(calc("=LAMBDA(value,value+1)(2)", &c), Variant::Integer(3));
}

#[test]
fn test_makearray_lambda() {
    let c = CellMap::new();
    assert_eq!(
        calc("=MAKEARRAY(2,3,LAMBDA(r,c,r*10+c))", &c),
        Variant::Array(
            vec![
                Variant::Integer(11),
                Variant::Integer(12),
                Variant::Integer(13),
                Variant::Integer(21),
                Variant::Integer(22),
                Variant::Integer(23),
            ]
            .into()
        )
    );
    assert!(evaluate(&fparse("=MAKEARRAY(0,2,LAMBDA(r,c,r+c))").unwrap(), &c).is_err());
}

#[test]
fn test_map_lambda() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(4),
        },
    );
    // MAP(A1:A3, LAMBDA(x, x*2)) → [4, 6, 8]
    assert_eq!(
        calc("=MAP(A1:A3, LAMBDA(x, x*2))", &c),
        Variant::Array(
            vec![
                Variant::Integer(4),
                Variant::Integer(6),
                Variant::Integer(8)
            ]
            .into()
        )
    );
}

#[test]
fn test_reduce_lambda() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    c.insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(4),
        },
    );
    // REDUCE(0, A1:A4, LAMBDA(acc, x, acc+x)) → 10
    assert_eq!(
        calc("=REDUCE(0, A1:A4, LAMBDA(acc, x, acc+x))", &c),
        Variant::Integer(10)
    );
    // REDUCE(1, A1:A4, LAMBDA(acc, x, acc*x)) → 24
    assert_eq!(
        calc("=REDUCE(1, A1:A4, LAMBDA(acc, x, acc*x))", &c),
        Variant::Integer(24)
    );
}

#[test]
fn test_scan_lambda() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    // SCAN(0, A1:A3, LAMBDA(acc, x, acc+x)) → [1, 3, 6] (cumulative sum)
    assert_eq!(
        calc("=SCAN(0, A1:A3, LAMBDA(acc, x, acc+x))", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(3),
                Variant::Integer(6)
            ]
            .into()
        )
    );
}

#[test]
fn test_let_with_map() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(20),
        },
    );
    // LET(factor, 3, MAP(A1:A2, LAMBDA(x, x*factor))) → [30, 60]
    assert_eq!(
        calc("=LET(factor, 3, MAP(A1:A2, LAMBDA(x, x*factor)))", &c),
        Variant::Array(vec![Variant::Integer(30), Variant::Integer(60)].into())
    );
}

#[test]
fn test_offset_negative_ref_error() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    // OFFSET(A1, -1, 0) goes to row 0 → #REF!
    assert_eq!(
        calc("=OFFSET(A1,-1,0)", &c),
        Variant::Error(ExcelError::Ref)
    );
    // OFFSET(A1, 0, -1) goes to col 0 → #REF!
    assert_eq!(
        calc("=OFFSET(A1,0,-1)", &c),
        Variant::Error(ExcelError::Ref)
    );
}

#[test]
fn test_vlookup_col_index_bounds() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    c.insert(
        (1, 3),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    // col_index=0 → #VALUE!
    assert_eq!(
        calc("=VLOOKUP(1,A1:C1,0,TRUE)", &c),
        Variant::Error(ExcelError::Value)
    );
    // col_index > width (3) → #REF!
    assert_eq!(
        calc("=VLOOKUP(1,A1:C1,5,TRUE)", &c),
        Variant::Error(ExcelError::Ref)
    );
    // col_index within range → normal
    assert_eq!(calc("=VLOOKUP(1,A1:C1,2,TRUE)", &c), Variant::Integer(2));
    // a fractional index is truncated, as in Excel
    assert_eq!(calc("=VLOOKUP(1,A1:C1,1.5,TRUE)", &c), Variant::Integer(1));
}

#[test]
fn test_hlookup_row_index_bounds() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(2)),
        ((2, 1), Variant::Str("one".into())),
        ((2, 2), Variant::Str("two".into())),
    ]);
    assert_eq!(
        calc("=HLOOKUP(2,A1:B2,2,FALSE)", &c),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=HLOOKUP(1,A1:B2,0,FALSE)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=HLOOKUP(1,A1:B2,3,FALSE)", &c),
        Variant::Error(ExcelError::Ref)
    );
    // a fractional index is truncated, as in Excel
    assert_eq!(calc("=HLOOKUP(1,A1:B2,1.5,FALSE)", &c), Variant::Integer(1));
}

#[test]
fn lookup_missing_key_precedes_invalid_return_index() {
    let cells = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(2)),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Integer(4)),
    ]);
    for name in ["HLOOKUP", "VLOOKUP"] {
        for (key, index, approximate, error) in [
            (99, 3, "FALSE", ExcelError::NA),
            (99, 0, "FALSE", ExcelError::NA),
            (0, 3, "TRUE", ExcelError::NA),
            (0, 0, "TRUE", ExcelError::NA),
            (1, 3, "FALSE", ExcelError::Ref),
            (1, 0, "TRUE", ExcelError::Value),
        ] {
            let formula = format!("={name}({key},A1:B2,{index},{approximate})");
            assert_eq!(calc(&formula, &cells), Variant::Error(error), "{formula}");
        }
    }
}

#[test]
fn db_truncates_period_and_month_and_bounds_the_extra_year() {
    let cells = CellMap::new();
    for (formula, expected) in [
        ("=DB(50000,5000,8,1.5,1.5)", 1041.666666666666),
        ("=DB(50000,5000,8,8.5,12)", 1668.548583984375),
        ("=DB(50000,5000,8,9.5,1)", 1497.63822555542),
        ("=DB(50000,5000,8.5,9,1)", 1603.018026270188),
        ("=DB(50000,5000,8,9,11.5)", 107.181072235107),
        ("=DB(0,500,8,2,12)", 0.0),
    ] {
        let value = calc(formula, &cells);
        assert!(
            matches!(value, Variant::Float(n) if (n - expected).abs() < 1e-9),
            "{formula}: {value:?}"
        );
    }
    for formula in ["=DB(50000,5000,8,9,12)", "=DB(50000,5000,8,10,1)"] {
        assert_eq!(
            calc(formula, &cells),
            Variant::Error(ExcelError::Num),
            "{formula}"
        );
    }
}

#[test]
fn test_approximate_lookup_binary_searches_unsorted_keys() {
    let vlookup = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("one".into())),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Str("three".into())),
        ((3, 1), Variant::Integer(2)),
        ((3, 2), Variant::Str("two".into())),
    ]);
    assert_eq!(
        calc("=VLOOKUP(2,A1:B3,2,TRUE)", &vlookup),
        Variant::Str("one".into())
    );

    let hlookup = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(3)),
        ((1, 3), Variant::Integer(2)),
        ((2, 1), Variant::Str("one".into())),
        ((2, 2), Variant::Str("three".into())),
        ((2, 3), Variant::Str("two".into())),
    ]);
    assert_eq!(
        calc("=HLOOKUP(2,A1:C2,2,TRUE)", &hlookup),
        Variant::Str("one".into())
    );
}

#[test]
fn test_wildcard_match_many_stars() {
    let c = CellMap::new();
    // Many-star pattern must complete without stack overflow or timeout
    assert_eq!(
        calc("=COUNTIF(A1:A1,\"*****hello\")", &c),
        Variant::Integer(0)
    );
    // Correct wildcard behavior
    let mut c2 = CellMap::new();
    c2.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("hello world".into()),
        },
    );
    assert_eq!(calc("=COUNTIF(A1:A1,\"*world\")", &c2), Variant::Integer(1));
    assert_eq!(calc("=COUNTIF(A1:A1,\"*xyz*\")", &c2), Variant::Integer(0));
}

#[test]
fn test_offset() {
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(20),
        },
    );
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(30),
        },
    );
    c.insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(40),
        },
    );
    c.insert(
        (3, 3),
        CellContent {
            formula: None,
            value: Variant::Str("far".into()),
        },
    );
    // OFFSET(A1, 1, 0) → A2 = 20
    assert_eq!(calc("=OFFSET(A1, 1, 0)", &c), Variant::Integer(20));
    // OFFSET(A1, 0, 1) → B1 = 30
    assert_eq!(calc("=OFFSET(A1, 0, 1)", &c), Variant::Integer(30));
    // OFFSET(A1, 2, 2) → C3 = "far"
    assert_eq!(calc("=OFFSET(A1, 2, 2)", &c), Variant::Str("far".into()));
    // OFFSET with negative offset: A2 → 1 row up = A1 = 10
    assert_eq!(calc("=OFFSET(A2, -1, 0)", &c), Variant::Integer(10));
    assert_eq!(
        calc("=OFFSET(A1,0,0,2,2)", &c),
        Variant::Array(
            vec![
                Variant::Integer(10),
                Variant::Integer(30),
                Variant::Integer(20),
                Variant::Integer(40),
            ]
            .into()
        )
    );
    assert_eq!(calc("=SUM(OFFSET(A1,0,0,2,2))", &c), Variant::Integer(100));
    assert_eq!(calc("=SUM(OFFSET(A1:B2,0,0))", &c), Variant::Integer(100));
}

#[test]
fn test_workday() {
    let c = CellMap::new();
    // DATE(2024,1,1) = Monday. 5 workdays later = Friday Jan 5
    // DATE(2024,1,1) serial: we use calc which returns Variant::Date; compare via float
    let start = calc("=DATE(2024,1,1)", &c);
    let result = calc("=WORKDAY(DATE(2024,1,1),5)", &c);
    let fri = calc("=DATE(2024,1,8)", &c); // Mon+5 workdays = Mon Jan 8
    assert_eq!(result, fri);
    // -1 workday from Monday = previous Friday
    let prev_fri = calc("=DATE(2023,12,29)", &c);
    assert_eq!(calc("=WORKDAY(DATE(2024,1,1),-1)", &c), prev_fri);
    // 0 days = same day
    assert_eq!(calc("=WORKDAY(DATE(2024,1,1),0)", &c), start);
}

#[test]
fn test_pmt() {
    let c = CellMap::new();
    // PMT(5%/12, 60 months, $10,000) ≈ -$188.71
    let result = match calc("=PMT(0.05/12,60,10000)", &c) {
        Variant::Float(f) => f,
        Variant::Integer(i) => i as f64,
        other => panic!("expected float, got {:?}", other),
    };
    assert!(
        (result + 188.71).abs() < 0.01,
        "PMT ≈ -188.71, got {}",
        result
    );
    // rate=0: PMT = -pv/nper
    assert_eq!(calc("=PMT(0,10,1000)", &c), Variant::Float(-100.0));
}

#[test]
fn test_ispmt() {
    let c = CellMap::new();
    match calc("=ISPMT(0.1,1,3,800000)", &c) {
        Variant::Float(value) => assert!((value + 53333.3333333333).abs() < 1e-8),
        other => panic!("ISPMT: {:?}", other),
    }
    assert_eq!(
        calc("=ISPMT(0.1,0,3,800000)", &c),
        Variant::Error(ExcelError::Num)
    );
}

#[test]
fn test_textsplit() {
    let c = CellMap::new();
    assert_eq!(
        calc("=TEXTSPLIT(\"a,b,c\",\",\")", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("b".into()),
                Variant::Str("c".into())
            ]
            .into()
        )
    );
    // ignore_empty
    assert_eq!(
        calc("=TEXTSPLIT(\"a,,b\",\",\",\"\",TRUE)", &c),
        Variant::Array(vec![Variant::Str("a".into()), Variant::Str("b".into())].into())
    );
    // single result → scalar
    assert_eq!(
        calc("=TEXTSPLIT(\"hello\",\",\")", &c),
        Variant::Str("hello".into())
    );
    assert_eq!(
        calc("=TEXTSPLIT(\"a,b;c\",\",\",\";\",FALSE,0,\"_\")", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("b".into()),
                Variant::Str("c".into()),
                Variant::Str("_".into())
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=TEXTSPLIT(\"a,bXc,d\",\",\",\"x\",FALSE,1,\"_\")", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("b".into()),
                Variant::Str("c".into()),
                Variant::Str("d".into())
            ]
            .into()
        )
    );
    // Array delimiters are accepted from a dynamic-array expression.
    assert_eq!(
        calc("=TEXTSPLIT(\"a,b;c\",VSTACK(\",\",\";\"),\"\",FALSE)", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("b".into()),
                Variant::Str("c".into())
            ]
            .into()
        )
    );
    // An omitted/empty column delimiter produces a single column.
    assert_eq!(
        calc("=TEXTSPLIT(\"a;b\",\"\",\";\")", &c),
        Variant::Array(vec![Variant::Str("a".into()), Variant::Str("b".into())].into())
    );
    assert_eq!(
        calc(
            "=TEXTSPLIT(\"a,b;c,d|e,f\",\",\",VSTACK(\";\",\"|\"),FALSE)",
            &c
        ),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("b".into()),
                Variant::Str("c".into()),
                Variant::Str("d".into()),
                Variant::Str("e".into()),
                Variant::Str("f".into())
            ]
            .into()
        )
    );
}

#[test]
fn test_filterxml() {
    let c = CellMap::new();
    assert_eq!(
        calc(
            "=FILTERXML(\"<root><item id=\"\"a\"\">A</item><item id=\"\"b\"\">B</item></root>\",\"//item\")",
            &c
        ),
        Variant::Array(vec![Variant::Str("A".into()), Variant::Str("B".into())].into())
    );
    assert_eq!(
        calc(
            "=FILTERXML(\"<root><item id=\"\"a\"\">A</item><item id=\"\"b\"\">B</item></root>\",\"//item/@id\")",
            &c
        ),
        Variant::Array(vec![Variant::Str("a".into()), Variant::Str("b".into())].into())
    );
    assert_eq!(
        calc(
            "=FILTERXML(\"<root><item>A</item></root>\",\"/root/item\")",
            &c
        ),
        Variant::Str("A".into())
    );
    assert_eq!(
        calc("=FILTERXML(\"<root>\",\"//item\")", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=FILTERXML(\"<root/>\",\"//item\")", &c),
        Variant::Error(ExcelError::NA)
    );
}

#[test]
fn test_textbefore_textafter() {
    let c = CellMap::new();
    assert_eq!(
        calc("=TEXTBEFORE(\"hello world\",\" \")", &c),
        Variant::Str("hello".into())
    );
    assert_eq!(
        calc("=TEXTAFTER(\"hello world\",\" \")", &c),
        Variant::Str("world".into())
    );
    // instance_num = 2
    assert_eq!(
        calc("=TEXTBEFORE(\"a-b-c\",\"-\",2)", &c),
        Variant::Str("a-b".into())
    );
    assert_eq!(
        calc("=TEXTAFTER(\"a-b-c\",\"-\",2)", &c),
        Variant::Str("c".into())
    );
    // negative instance_num (from end)
    assert_eq!(
        calc("=TEXTBEFORE(\"a-b-c\",\"-\",-1)", &c),
        Variant::Str("a-b".into())
    );
    // not found → #N/A
    assert_eq!(
        calc("=TEXTBEFORE(\"hello\",\",\")", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=TEXTBEFORE(\"Socrates\",\" \",1,0,1)", &c),
        Variant::Str("Socrates".into())
    );
    assert_eq!(
        calc("=TEXTAFTER(\"Socrates\",\" \",1,0,1)", &c),
        Variant::Str(String::new().into())
    );
    assert_eq!(
        calc("=TEXTBEFORE(\"hello\",\"\",-1)", &c),
        Variant::Str("hello".into())
    );
    assert_eq!(
        calc("=TEXTAFTER(\"hello\",\"\")", &c),
        Variant::Str("hello".into())
    );
    assert_eq!(
        calc("=TEXTBEFORE(\"hello\",\",\",1,0,0,\"missing\")", &c),
        Variant::Str("missing".into())
    );
}

#[test]
fn test_valuetotext() {
    let c = CellMap::new();
    assert_eq!(calc("=VALUETOTEXT(42)", &c), Variant::Str("42".into()));
    assert_eq!(calc("=VALUETOTEXT(3.14)", &c), Variant::Str("3.14".into()));
    assert_eq!(calc("=VALUETOTEXT(TRUE)", &c), Variant::Str("TRUE".into()));
    assert_eq!(calc("=VALUETOTEXT(\"hi\")", &c), Variant::Str("hi".into()));
    assert_eq!(
        calc("=VALUETOTEXT(\"hi\",1)", &c),
        Variant::Str("\"hi\"".into())
    );
}

#[test]
fn test_take_drop() {
    let c = CellMap::new();
    // TAKE first 3 of [1,2,3,4,5]
    assert_eq!(
        calc("=TAKE(SEQUENCE(5),3)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3)
            ]
            .into()
        )
    );
    // TAKE last 2
    assert_eq!(
        calc("=TAKE(SEQUENCE(5),-2)", &c),
        Variant::Array(vec![Variant::Integer(4), Variant::Integer(5)].into())
    );
    // DROP first 2
    assert_eq!(
        calc("=DROP(SEQUENCE(5),2)", &c),
        Variant::Array(
            vec![
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(5)
            ]
            .into()
        )
    );
    // DROP last 3
    assert_eq!(
        calc("=DROP(SEQUENCE(5),-3)", &c),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(2)].into())
    );
    // TAKE more than available → all
    assert_eq!(
        calc("=TAKE(SEQUENCE(3),10)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3)
            ]
            .into()
        )
    );
    assert!(evaluate(&fparse("=TAKE(SEQUENCE(3),1.5)").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=DROP(SEQUENCE(3),0)").unwrap(), &c).is_err());
}

#[test]
fn test_aggregate_functions_flatten_formula_arrays() {
    let mut cells = CellMap::new();
    cells.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    cells.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    cells.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    assert_eq!(calc("=SUM(TRANSPOSE(A1:A3))", &cells), Variant::Integer(6));
    assert_eq!(calc("=SUM(SEQUENCE(3))", &cells), Variant::Integer(6));
}

#[test]
fn test_vstack_hstack() {
    let c = CellMap::new();
    // VSTACK concatenates arrays
    assert_eq!(
        calc("=VSTACK(SEQUENCE(3),SEQUENCE(2))", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(1),
                Variant::Integer(2),
            ]
            .into()
        )
    );
    // HSTACK preserves the row shape of its 2-row inputs.
    assert_eq!(
        calc("=HSTACK(SEQUENCE(2),SEQUENCE(2))", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(2),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=HSTACK(SEQUENCE(2),SEQUENCE(3))", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(2),
                Variant::Error(ExcelError::NA),
                Variant::Integer(3),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=VSTACK(SEQUENCE(1,2),SEQUENCE(2,1))", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(1),
                Variant::Error(ExcelError::NA),
                Variant::Integer(2),
                Variant::Error(ExcelError::NA),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=EXPAND(SEQUENCE(2,2),3,4,0)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(0),
                Variant::Integer(0),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(0),
                Variant::Integer(0),
                Variant::Integer(0),
                Variant::Integer(0),
                Variant::Integer(0),
                Variant::Integer(0),
            ]
            .into()
        )
    );
    assert!(matches!(
        calc("=EXPAND(SEQUENCE(2),1,1,0)", &c),
        Variant::Error(ExcelError::Num)
    ));
}

#[test]
fn test_trimrange() {
    let c = cells_from(&[((2, 2), Variant::Integer(1)), ((3, 3), Variant::Integer(2))]);
    assert_eq!(
        calc("=TRIMRANGE(A1:C4)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Empty,
                Variant::Empty,
                Variant::Integer(2),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=TRIMRANGE(A1:C4,0,0)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Empty,
                Variant::Empty,
                Variant::Empty,
                Variant::Integer(1),
                Variant::Empty,
                Variant::Empty,
                Variant::Empty,
                Variant::Integer(2),
                Variant::Empty,
                Variant::Empty,
                Variant::Empty,
            ]
            .into()
        )
    );
    assert!(evaluate(&fparse("=TRIMRANGE(A1:C4,4,3)").unwrap(), &c).is_err());
}

#[test]
fn test_groupby() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((2, 1), Variant::Str("b".into())),
        ((3, 1), Variant::Str("a".into())),
        ((4, 1), Variant::Str("b".into())),
        ((1, 2), Variant::Integer(1)),
        ((2, 2), Variant::Integer(2)),
        ((3, 2), Variant::Integer(3)),
        ((4, 2), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=GROUPBY(A1:A4,B1:B4,\"SUM\",,0)", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:A4,B1:B4,\"COUNT\",,0)", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(2),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:A4,B1:B4,LAMBDA(values,SUM(values)),,0)", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc(
            "=GROUPBY(A1:A4,B1:B4,HSTACK(LAMBDA(values,SUM(values)),LAMBDA(values,MAX(values))),,0)",
            &c
        ),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(4),
                Variant::Integer(3),
                Variant::Str("b".into()),
                Variant::Integer(6),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc(
            "=GROUPBY(A1:A4,B1:B4,LAMBDA(values,total,SUM(values)/SUM(total)),,0)",
            &c
        ),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Float(0.4),
                Variant::Str("b".into()),
                Variant::Float(0.6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:A4,B1:B4,HSTACK(SUM,AVERAGE),,0)", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(4),
                Variant::Float(2.0),
                Variant::Str("b".into()),
                Variant::Integer(6),
                Variant::Float(3.0),
            ]
            .into()
        )
    );
    let mut c_multi = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((2, 1), Variant::Str("a".into())),
        ((3, 1), Variant::Str("b".into())),
        ((4, 1), Variant::Str("b".into())),
        ((1, 2), Variant::Str("x".into())),
        ((2, 2), Variant::Str("y".into())),
        ((3, 2), Variant::Str("x".into())),
        ((4, 2), Variant::Str("y".into())),
        ((1, 3), Variant::Integer(1)),
        ((2, 3), Variant::Integer(2)),
        ((3, 3), Variant::Integer(3)),
        ((4, 3), Variant::Integer(4)),
    ]);
    for (row, value) in [(1, 10), (2, 20), (3, 30), (4, 40)] {
        c_multi.insert(
            (row, 4),
            CellContent {
                formula: None,
                value: Variant::Integer(value),
            },
        );
    }
    assert_eq!(
        calc("=GROUPBY(A1:B4,C1:C4,\"SUM\",,0)", &c_multi),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(1),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(3),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:B4,C1:D4,\"SUM\",,0)", &c_multi),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(3),
                Variant::Integer(30),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(4),
                Variant::Integer(40),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:B4,C1:D4,\"SUM\",0,0,VSTACK(1,-1))", &c_multi),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(4),
                Variant::Integer(40),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(3),
                Variant::Integer(30),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:B4,C1:D4,\"SUM\",0,2)", &c_multi),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Str("a".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(3),
                Variant::Integer(30),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(3),
                Variant::Integer(30),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(4),
                Variant::Integer(40),
                Variant::Str("b".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(7),
                Variant::Integer(70),
                Variant::Str("Total".into()),
                Variant::Empty,
                Variant::Integer(10),
                Variant::Integer(100),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:B4,C1:D4,\"SUM\",0,-2)", &c_multi),
        Variant::Array(
            vec![
                Variant::Str("Total".into()),
                Variant::Empty,
                Variant::Integer(10),
                Variant::Integer(100),
                Variant::Str("a".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(3),
                Variant::Integer(30),
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Str("b".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(7),
                Variant::Integer(70),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(3),
                Variant::Integer(30),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(4),
                Variant::Integer(40),
            ]
            .into()
        )
    );
    let interleaved = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((2, 1), Variant::Str("b".into())),
        ((3, 1), Variant::Str("a".into())),
        ((4, 1), Variant::Str("b".into())),
        ((1, 2), Variant::Str("x".into())),
        ((2, 2), Variant::Str("x".into())),
        ((3, 2), Variant::Str("y".into())),
        ((4, 2), Variant::Str("y".into())),
        ((1, 3), Variant::Integer(1)),
        ((2, 3), Variant::Integer(2)),
        ((3, 3), Variant::Integer(3)),
        ((4, 3), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=GROUPBY(A1:B4,C1:C4,\"SUM\",0,2)", &interleaved),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(1),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(3),
                Variant::Str("a".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(6),
                Variant::Str("Total".into()),
                Variant::Empty,
                Variant::Integer(10),
            ]
            .into()
        )
    );
    let c_headers = cells_from(&[
        ((1, 1), Variant::Str("Category".into())),
        ((2, 1), Variant::Str("a".into())),
        ((3, 1), Variant::Str("b".into())),
        ((4, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Str("Amount".into())),
        ((2, 2), Variant::Integer(1)),
        ((3, 2), Variant::Integer(2)),
        ((4, 2), Variant::Integer(3)),
    ]);
    assert_eq!(
        calc("=GROUPBY(A1:A4,B1:B4,SUM,3,1)", &c_headers),
        Variant::Array(
            vec![
                Variant::Str("Category".into()),
                Variant::Str("Amount".into()),
                Variant::Str("a".into()),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Integer(2),
                Variant::Str("Total".into()),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=GROUPBY(A1:A4,B1:B4,SUM,2,0)", &c),
        Variant::Array(
            vec![
                Variant::Str("Field1".into()),
                Variant::Str("Values".into()),
                Variant::Str("a".into()),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Integer(6),
            ]
            .into()
        )
    );
}

#[test]
fn test_pivotby() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((2, 1), Variant::Str("a".into())),
        ((3, 1), Variant::Str("b".into())),
        ((4, 1), Variant::Str("b".into())),
        ((1, 2), Variant::Str("x".into())),
        ((2, 2), Variant::Str("y".into())),
        ((3, 2), Variant::Str("x".into())),
        ((4, 2), Variant::Str("y".into())),
        ((1, 3), Variant::Integer(1)),
        ((2, 3), Variant::Integer(2)),
        ((3, 3), Variant::Integer(3)),
        ((4, 3), Variant::Integer(4)),
        ((1, 4), Variant::Integer(10)),
        ((2, 4), Variant::Integer(20)),
        ((3, 4), Variant::Integer(30)),
        ((4, 4), Variant::Integer(40)),
        ((1, 5), Variant::Boolean(true)),
        ((2, 5), Variant::Boolean(false)),
        ((3, 5), Variant::Boolean(true)),
        ((4, 5), Variant::Boolean(false)),
    ]);
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,\"SUM\",,0,,0)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    let c_with_headers = cells_from(&[
        ((1, 1), Variant::Str("Category".into())),
        ((2, 1), Variant::Str("a".into())),
        ((3, 1), Variant::Str("a".into())),
        ((4, 1), Variant::Str("b".into())),
        ((5, 1), Variant::Str("b".into())),
        ((1, 2), Variant::Str("Year".into())),
        ((2, 2), Variant::Str("x".into())),
        ((3, 2), Variant::Str("y".into())),
        ((4, 2), Variant::Str("x".into())),
        ((5, 2), Variant::Str("y".into())),
        ((1, 3), Variant::Str("Amount".into())),
        ((2, 3), Variant::Integer(1)),
        ((3, 3), Variant::Integer(2)),
        ((4, 3), Variant::Integer(3)),
        ((5, 3), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=PIVOTBY(A1:A5,B1:B5,C1:C5,SUM,1,0,,0)", &c_with_headers),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A5,B1:B5,C1:C5,SUM,,0,,0)", &c_with_headers),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A5,B1:B5,C1:C5,SUM,3,0,,0)", &c_with_headers),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:D4,\"SUM\",,0,,0)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(30),
                Variant::Integer(4),
                Variant::Integer(40),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,\"SUM\",2,0,1,0,1,E1:E4)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Str("b".into()),
                Variant::Integer(3),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,\"SUM\",2,1,1,1,1)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("Total".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(7),
                Variant::Str("Total".into()),
                Variant::Integer(4),
                Variant::Integer(6),
                Variant::Integer(10),
            ]
            .into()
        )
    );
    let composite = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((2, 1), Variant::Str("a".into())),
        ((3, 1), Variant::Str("b".into())),
        ((4, 1), Variant::Str("b".into())),
        ((1, 2), Variant::Str("x".into())),
        ((2, 2), Variant::Str("y".into())),
        ((3, 2), Variant::Str("x".into())),
        ((4, 2), Variant::Str("y".into())),
        ((1, 3), Variant::Str("x".into())),
        ((2, 3), Variant::Str("y".into())),
        ((3, 3), Variant::Str("x".into())),
        ((4, 3), Variant::Str("y".into())),
        ((1, 4), Variant::Integer(10)),
        ((2, 4), Variant::Integer(20)),
        ((3, 4), Variant::Integer(30)),
        ((4, 4), Variant::Integer(40)),
    ]);
    assert_eq!(
        calc("=PIVOTBY(A1:B4,C1:C4,D1:D4,\"SUM\",,0,,0)", &composite),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(10),
                Variant::Integer(0),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(0),
                Variant::Integer(20),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(30),
                Variant::Integer(0),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(0),
                Variant::Integer(40),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,\"SUM\",0,0,,0)", &c),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc(
            "=PIVOTBY(A1:A4,B1:B4,C1:C4,PERCENTOF,0,1,1,0,1,SEQUENCE(4,1),2)",
            &c
        ),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Float(0.1),
                Variant::Float(0.2),
                Variant::Float(0.3),
                Variant::Str("b".into()),
                Variant::Float(0.3),
                Variant::Float(0.4),
                Variant::Float(0.7),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,\"SUM\",2,0,-2,0,1)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,\"SUM\",2,0,1,0,-2)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("y".into()),
                Variant::Str("x".into()),
                Variant::Str("a".into()),
                Variant::Integer(2),
                Variant::Integer(1),
                Variant::Str("b".into()),
                Variant::Integer(4),
                Variant::Integer(3),
            ]
            .into()
        )
    );
    assert_eq!(
        calc(
            "=PIVOTBY(A1:B4,C1:C4,D1:D4,\"SUM\",2,0,HSTACK(-2,1),0)",
            &composite
        ),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(0),
                Variant::Integer(20),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(0),
                Variant::Integer(40),
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(10),
                Variant::Integer(0),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(30),
                Variant::Integer(0),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:B4,C1:C4,D1:D4,\"SUM\",0,2,1,0)", &composite),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Str("x".into()),
                Variant::Integer(10),
                Variant::Integer(0),
                Variant::Integer(10),
                Variant::Str("a".into()),
                Variant::Str("y".into()),
                Variant::Integer(0),
                Variant::Integer(20),
                Variant::Integer(20),
                Variant::Str("a".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(10),
                Variant::Integer(20),
                Variant::Integer(30),
                Variant::Str("b".into()),
                Variant::Str("x".into()),
                Variant::Integer(30),
                Variant::Integer(0),
                Variant::Integer(30),
                Variant::Str("b".into()),
                Variant::Str("y".into()),
                Variant::Integer(0),
                Variant::Integer(40),
                Variant::Integer(40),
                Variant::Str("b".into()),
                Variant::Str("Subtotal".into()),
                Variant::Integer(30),
                Variant::Integer(40),
                Variant::Integer(70),
            ]
            .into()
        )
    );
    let col_composite = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((2, 1), Variant::Str("a".into())),
        ((3, 1), Variant::Str("a".into())),
        ((4, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Str("p".into())),
        ((2, 2), Variant::Str("p".into())),
        ((3, 2), Variant::Str("q".into())),
        ((4, 2), Variant::Str("q".into())),
        ((1, 3), Variant::Str("x".into())),
        ((2, 3), Variant::Str("y".into())),
        ((3, 3), Variant::Str("x".into())),
        ((4, 3), Variant::Str("y".into())),
        ((1, 4), Variant::Integer(1)),
        ((2, 4), Variant::Integer(2)),
        ((3, 4), Variant::Integer(3)),
        ((4, 4), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc(
            "=PIVOTBY(A1:A4,B1:C4,D1:D4,\"SUM\",0,0,1,2)",
            &col_composite
        ),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(7),
                Variant::Empty,
                Variant::Empty,
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(7),
                Variant::Integer(10),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,HSTACK(SUM,AVERAGE),,0,,0)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Float(1.0),
                Variant::Integer(2),
                Variant::Float(2.0),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Float(3.0),
                Variant::Integer(4),
                Variant::Float(4.0),
            ]
            .into()
        )
    );
    assert_eq!(
        calc(
            "=PIVOTBY(A1:A4,B1:B4,C1:C4,HSTACK(LAMBDA(x,SUM(x)),LAMBDA(x,MAX(x))),,0,,0)",
            &c
        ),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(2),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc(
            "=PIVOTBY(A1:A4,B1:B4,C1:C4,LAMBDA(subset,total,SUM(subset)/SUM(total)),0,1,1,0,1,SEQUENCE(4,1),2)",
            &c
        ),
        Variant::Array(
            vec![
                Variant::Str("a".into()),
                Variant::Float(0.1),
                Variant::Float(0.2),
                Variant::Float(0.3),
                Variant::Str("b".into()),
                Variant::Float(0.3),
                Variant::Float(0.4),
                Variant::Float(0.7),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=PIVOTBY(A1:A4,B1:B4,C1:C4,VSTACK(SUM,AVERAGE),,0,,0)", &c),
        Variant::Array(
            vec![
                Variant::Empty,
                Variant::Str("x".into()),
                Variant::Str("y".into()),
                Variant::Str("a".into()),
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Str("a".into()),
                Variant::Float(1.0),
                Variant::Float(2.0),
                Variant::Str("b".into()),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Str("b".into()),
                Variant::Float(3.0),
                Variant::Float(4.0),
            ]
            .into()
        )
    );
}

#[test]
fn test_choosecols_chooserows() {
    let c = CellMap::new();
    // CHOOSECOLS(SEQUENCE(5), 1, 3, 5) → [1, 3, 5]
    assert_eq!(
        calc("=CHOOSECOLS(SEQUENCE(5),1,3,5)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(3),
                Variant::Integer(5)
            ]
            .into()
        )
    );
    // Negative index: -1 = last element
    assert_eq!(calc("=CHOOSECOLS(SEQUENCE(5),-1)", &c), Variant::Integer(5));
    // CHOOSEROWS (same logic)
    assert_eq!(
        calc("=CHOOSEROWS(SEQUENCE(4),2,4)", &c),
        Variant::Array(vec![Variant::Integer(2), Variant::Integer(4)].into())
    );
    // Out-of-bounds → #VALUE!
    assert_eq!(
        calc("=CHOOSECOLS(SEQUENCE(3),5)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=CHOOSECOLS(SEQUENCE(2,3),3,1)", &c),
        Variant::Array(
            vec![
                Variant::Integer(3),
                Variant::Integer(1),
                Variant::Integer(6),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=CHOOSEROWS(SEQUENCE(2,3),2)", &c),
        Variant::Array(
            vec![
                Variant::Integer(4),
                Variant::Integer(5),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=CHOOSECOLS(SEQUENCE(2,3),1.5)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=CHOOSEROWS(SEQUENCE(3),1.5)", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_combin() {
    let c = CellMap::new();
    assert_eq!(calc("=COMBIN(4,2)", &c), Variant::Integer(6));
    assert_eq!(calc("=COMBIN(10,3)", &c), Variant::Integer(120));
    assert_eq!(calc("=COMBIN(0,0)", &c), Variant::Integer(1));
    assert_eq!(calc("=COMBIN(5,0)", &c), Variant::Integer(1));
    assert_eq!(calc("=COMBIN(5,5)", &c), Variant::Integer(1));
    // Error cases
    assert_eq!(calc("=COMBIN(3,5)", &c), Variant::Error(ExcelError::Num));
    assert_eq!(calc("=COMBIN(-1,0)", &c), Variant::Error(ExcelError::Num));
    assert_eq!(calc("=COMBIN(5,-1)", &c), Variant::Error(ExcelError::Num));
}

#[test]
fn test_dget() {
    // Database (A1:B4):
    //   A1=Name  B1=Score
    //   A2=Alice B2=90
    //   A3=Bob   B3=75
    //   A4=Carol B4=85
    // Criteria (D1:D2):
    //   D1=Name  D2=Alice
    let mut c = CellMap::new();
    // headers
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Name".into()),
        },
    );
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Str("Score".into()),
        },
    );
    // data rows
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Alice".into()),
        },
    );
    c.insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(90),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Bob".into()),
        },
    );
    c.insert(
        (3, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(75),
        },
    );
    c.insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Carol".into()),
        },
    );
    c.insert(
        (4, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(85),
        },
    );
    // criteria: Name = Alice
    c.insert(
        (1, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Name".into()),
        },
    );
    c.insert(
        (2, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Alice".into()),
        },
    );

    // DGET by field name
    assert_eq!(
        calc("=DGET(A1:B4,\"Score\",D1:D2)", &c),
        Variant::Integer(90)
    );
    // DGET by field index
    assert_eq!(calc("=DGET(A1:B4,2,D1:D2)", &c), Variant::Integer(90));

    // No match → #VALUE!
    c.insert(
        (2, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Zara".into()),
        },
    );
    assert_eq!(
        calc("=DGET(A1:B4,\"Score\",D1:D2)", &c),
        Variant::Error(ExcelError::Value)
    );

    // Multiple matches → #NUM!
    c.insert(
        (2, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Alice".into()),
        },
    );
    c.insert(
        (3, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Bob".into()),
        },
    );
    // criteria D1:D3 with two rows: Alice OR Bob
    c.insert(
        (1, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Name".into()),
        },
    );
    assert_eq!(
        calc("=DGET(A1:B4,\"Score\",D1:D3)", &c),
        Variant::Error(ExcelError::Num)
    );
}

#[test]
fn test_dsum_daverage_dcount_dmax_dmin() {
    // Database (A1:B5):
    //   A1=Name  B1=Score
    //   A2=Alice B2=90
    //   A3=Bob   B3=70
    //   A4=Alice B4=80
    //   A5=Carol B5=60
    // Criteria (D1:D2): Name = Alice
    let mut c = CellMap::new();
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Name".into()),
        },
    );
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Str("Score".into()),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Alice".into()),
        },
    );
    c.insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(90),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Bob".into()),
        },
    );
    c.insert(
        (3, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(70),
        },
    );
    c.insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Alice".into()),
        },
    );
    c.insert(
        (4, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(80),
        },
    );
    c.insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Str("Carol".into()),
        },
    );
    c.insert(
        (5, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(60),
        },
    );
    c.insert(
        (1, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Name".into()),
        },
    );
    c.insert(
        (2, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Alice".into()),
        },
    );

    // DSUM: 90 + 80 = 170
    assert_eq!(
        calc("=DSUM(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(170)
    );
    assert_eq!(calc("=DSUM(A1:B5,2,D1:D2)", &c), Variant::Integer(170));
    // DAVERAGE: (90 + 80) / 2 = 85.0
    assert_eq!(
        calc("=DAVERAGE(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Float(85.0)
    );
    // DCOUNT: 2 numeric values
    assert_eq!(
        calc("=DCOUNT(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(2)
    );
    // DCOUNTA: 2 non-empty values
    assert_eq!(
        calc("=DCOUNTA(A1:B5,\"Name\",D1:D2)", &c),
        Variant::Integer(2)
    );
    // DMAX: 90
    assert_eq!(
        calc("=DMAX(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(90)
    );
    // DMIN: 80
    assert_eq!(
        calc("=DMIN(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(80)
    );
    assert_eq!(
        calc("=DPRODUCT(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(7200)
    );
    match calc("=DSTDEV(A1:B5,\"Score\",D1:D2)", &c) {
        Variant::Float(value) => assert!((value - 7.0710678119).abs() < 1e-9),
        other => panic!("DSTDEV unexpected: {:?}", other),
    }
    match calc("=DSTDEVP(A1:B5,\"Score\",D1:D2)", &c) {
        Variant::Float(value) => assert!((value - 5.0).abs() < 1e-9),
        other => panic!("DSTDEVP unexpected: {:?}", other),
    }
    assert_eq!(
        calc("=DVAR(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Float(50.0)
    );
    assert_eq!(
        calc("=DVARP(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Float(25.0)
    );

    // A criteria range containing only its header selects every record.
    assert_eq!(
        calc("=DSUM(A1:B5,\"Score\",D1:D1)", &c),
        Variant::Integer(300)
    );
    assert_eq!(
        calc("=DCOUNT(A1:B5,\"Score\",D1:D1)", &c),
        Variant::Integer(4)
    );
    assert_eq!(
        calc("=DGET(A1:B5,\"Score\",D1:D1)", &c),
        Variant::Error(ExcelError::Num)
    );

    // No matches → DSUM=0, DAVERAGE=#DIV/0!, DCOUNT=0, DMAX=0, DMIN=0
    c.insert(
        (2, 4),
        CellContent {
            formula: None,
            value: Variant::Str("Zara".into()),
        },
    );
    assert_eq!(
        calc("=DSUM(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(0)
    );
    assert_eq!(
        calc("=DAVERAGE(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Error(ExcelError::DivZero)
    );
    assert_eq!(
        calc("=DCOUNT(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(0)
    );
    assert_eq!(
        calc("=DMAX(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(0)
    );
    assert_eq!(
        calc("=DMIN(A1:B5,\"Score\",D1:D2)", &c),
        Variant::Integer(0)
    );
}

#[test]
fn test_statistical_summary_functions() {
    let mut c = CellMap::new();
    assert_eq!(calc("=SUM(\"2\",TRUE)", &c), Variant::Integer(3));
    assert_eq!(calc("=AVERAGE(\"2\",TRUE)", &c), Variant::Float(1.5));
    assert_eq!(calc("=AVERAGE(3,\"2\")", &c), Variant::Float(2.5));
    c.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    c.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Str("2".into()),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Boolean(true),
        },
    );
    assert_eq!(calc("=SUM(A1:A3)", &c), Variant::Integer(1));
    assert_eq!(calc("=AVERAGE(A1:A3)", &c), Variant::Float(1.0));
    assert_eq!(calc("=MODE.SNGL(1,2,2,3)", &c), Variant::Integer(2));
    match calc("=VARA(1,2,TRUE,\"x\")", &c) {
        Variant::Float(value) => assert!((value - 2.0 / 3.0).abs() < 1e-12),
        other => panic!("VARA: {:?}", other),
    }
    match calc("=VARPA(1,2,TRUE,\"x\")", &c) {
        Variant::Float(value) => assert!((value - 0.5).abs() < 1e-12),
        other => panic!("VARPA: {:?}", other),
    }
    match calc("=STDEVA(1,2,TRUE,\"x\")", &c) {
        Variant::Float(value) => assert!((value - (2.0_f64 / 3.0).sqrt()).abs() < 1e-12),
        other => panic!("STDEVA: {:?}", other),
    }
    match calc("=STDEVPA(1,2,TRUE,\"x\")", &c) {
        Variant::Float(value) => assert!((value - 0.5_f64.sqrt()).abs() < 1e-12),
        other => panic!("STDEVPA: {:?}", other),
    }
    for (row, value) in [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 100.0, 200.0]
        .into_iter()
        .enumerate()
    {
        c.insert(
            (row as u32 + 1, 1),
            CellContent {
                formula: None,
                value: Variant::Float(value),
            },
        );
    }
    assert_eq!(calc("=RANK.EQ(2,A1:A3,0)", &c), Variant::Integer(2));
    assert_eq!(calc("=TRIMMEAN(A1:A8,0.5)", &c), Variant::Float(4.5));
    c.insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Float(2.0),
        },
    );
    c.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Float(2.0),
        },
    );
    assert_eq!(calc("=RANK.AVG(2,A1:A3,0)", &c), Variant::Float(1.5));
    for (row, value) in [3.0, 5.0, 100.0].into_iter().enumerate() {
        c.insert(
            (row as u32 + 1, 2),
            CellContent {
                formula: None,
                value: Variant::Float(value),
            },
        );
    }
    assert_eq!(
        calc("=FREQUENCY(A1:A8,B1:B3)", &c),
        Variant::Array(
            vec![
                Variant::Integer(3),
                Variant::Integer(2),
                Variant::Integer(2),
                Variant::Integer(1),
            ]
            .into()
        )
    );
    match calc("=SKEW(1,2,3,4,5)", &c) {
        Variant::Float(value) => assert!(value.abs() < 1e-12),
        other => panic!("SKEW unexpected: {:?}", other),
    }
    match calc("=SKEW.P(1,2,3,4,5)", &c) {
        Variant::Float(value) => assert!(value.abs() < 1e-12),
        other => panic!("SKEW.P unexpected: {:?}", other),
    }
    match calc("=KURT(1,2,3,4,5)", &c) {
        Variant::Float(value) => assert!((value + 1.2).abs() < 1e-12),
        other => panic!("KURT unexpected: {:?}", other),
    }
}

#[test]
fn test_financial_functions() {
    let c = CellMap::new();

    // FV: invest 1000 at 5%/yr for 3 years, no recurring payment → 1157.625
    match calc("=FV(0.05,3,0,-1000)", &c) {
        Variant::Float(f) => assert!((f - 1157.625).abs() < 0.01),
        other => panic!("FV unexpected: {:?}", other),
    }

    // PV: what is the PV of FV=1157.625 in 3 years at 5%?
    match calc("=PV(0.05,3,0,1157.625)", &c) {
        Variant::Float(f) => assert!((f + 1000.0).abs() < 0.01),
        other => panic!("PV unexpected: {:?}", other),
    }

    // PMT round-trip: 5% for 3 years, pv=1000
    let pmt_val = match calc("=PMT(0.05,3,-1000)", &c) {
        Variant::Float(f) => f,
        other => panic!("PMT unexpected: {:?}", other),
    };
    assert!((pmt_val - 367.2088).abs() < 0.01);

    // NPER: how many periods to pay off pv=1000 at 5% with pmt=-367.21?
    match calc("=NPER(0.05,-367.2088,1000)", &c) {
        Variant::Float(f) => assert!((f - 3.0).abs() < 0.01),
        other => panic!("NPER unexpected: {:?}", other),
    }

    // RATE: 3 periods, pmt=-367.21, pv=1000 → should converge to ~5%
    match calc("=RATE(3,-367.2088,1000)", &c) {
        Variant::Float(f) => assert!((f - 0.05).abs() < 1e-5),
        other => panic!("RATE unexpected: {:?}", other),
    }

    // IPMT: interest portion of period 1 payment on 1000 at 5% for 3 periods
    // period 1 interest = 1000 * 0.05 = 50
    match calc("=IPMT(0.05,1,3,1000)", &c) {
        Variant::Float(f) => assert!((f + 50.0).abs() < 0.01),
        other => panic!("IPMT unexpected: {:?}", other),
    }

    // PPMT: principal portion = PMT - IPMT = 367.21 - 50 = 317.21
    match calc("=PPMT(0.05,1,3,1000)", &c) {
        Variant::Float(f) => assert!((f + 317.21).abs() < 0.01),
        other => panic!("PPMT unexpected: {:?}", other),
    }

    // NPV: cash flows [50, 60, 70] at 10%
    // Excel NPV discounts each arg: 50/1.1 + 60/1.21 + 70/1.331 ≈ 147.63
    let c_npv = cells_from(&[
        ((1, 1), Variant::Float(50.0)),
        ((2, 1), Variant::Float(60.0)),
        ((3, 1), Variant::Float(70.0)),
    ]);
    match calc("=NPV(0.1,A1:A3)", &c_npv) {
        Variant::Float(f) => assert!((f - 147.63).abs() < 0.01),
        other => panic!("NPV unexpected: {:?}", other),
    }

    // IRR: cash flows [-100, 40, 60, 50] → find r where -100 + 40/(1+r) + 60/(1+r)^2 + 50/(1+r)^3 = 0
    // Verify: NPV at found rate ≈ 0
    let c_irr = cells_from(&[
        ((1, 1), Variant::Float(-100.0)),
        ((2, 1), Variant::Float(40.0)),
        ((3, 1), Variant::Float(60.0)),
        ((4, 1), Variant::Float(50.0)),
    ]);
    let irr_rate = match calc("=IRR(A1:A4)", &c_irr) {
        Variant::Float(f) => f,
        other => panic!("IRR unexpected: {:?}", other),
    };
    // Verify NPV ≈ 0 at that rate
    let npv_check = -100.0
        + 40.0 / (1.0 + irr_rate)
        + 60.0 / (1.0 + irr_rate).powi(2)
        + 50.0 / (1.0 + irr_rate).powi(3);
    assert!(
        npv_check.abs() < 0.001,
        "IRR: NPV at found rate should be ~0, got {}",
        npv_check
    );

    // MIRR: [-120, 50, 60, 70] at finance_rate=10%, reinvest_rate=12%
    // pv_neg = -120; fv_pos = 50*1.12^2 + 60*1.12 + 70 = 199.92
    // MIRR = (199.92/120)^(1/3) - 1 ≈ 18.58%
    let c_mirr = cells_from(&[
        ((1, 1), Variant::Float(-120.0)),
        ((2, 1), Variant::Float(50.0)),
        ((3, 1), Variant::Float(60.0)),
        ((4, 1), Variant::Float(70.0)),
    ]);
    match calc("=MIRR(A1:A4,0.1,0.12)", &c_mirr) {
        Variant::Float(f) => assert!((f - 0.1858).abs() < 0.001),
        other => panic!("MIRR unexpected: {:?}", other),
    }

    // XNPV: values=[-100, 50, 60] at dates=[0, 180, 365] (serial days from base)
    // Using small day numbers to simplify: date0=1, date1=181, date2=366
    let c_xnpv = cells_from(&[
        ((1, 1), Variant::Float(-100.0)),
        ((1, 2), Variant::Integer(1)),
        ((2, 1), Variant::Float(50.0)),
        ((2, 2), Variant::Integer(181)),
        ((3, 1), Variant::Float(60.0)),
        ((3, 2), Variant::Integer(366)),
    ]);
    match calc("=XNPV(0.1,A1:A3,B1:B3)", &c_xnpv) {
        Variant::Float(f) => {
            let expected =
                -100.0 + 50.0 / 1.1f64.powf(180.0 / 365.0) + 60.0 / 1.1f64.powf(365.0 / 365.0);
            assert!(
                (f - expected).abs() < 0.01,
                "XNPV: got {}, expected {}",
                f,
                expected
            );
        }
        other => panic!("XNPV unexpected: {:?}", other),
    }

    // XIRR: same cash flows, find rate where XNPV=0
    match calc("=XIRR(A1:A3,B1:B3)", &c_xnpv) {
        Variant::Float(f) => assert!(f > 0.0 && f < 2.0, "XIRR out of range: {}", f),
        other => panic!("XIRR unexpected: {:?}", other),
    }

    let c_schedule = cells_from(&[((1, 1), Variant::Float(0.1)), ((2, 1), Variant::Float(0.2))]);
    match calc("=FVSCHEDULE(100,A1:A2)", &c_schedule) {
        Variant::Float(value) => assert!((value - 132.0).abs() < 1e-12),
        other => panic!("FVSCHEDULE unexpected: {:?}", other),
    }
    match calc("=DOLLARDE(1.02,16)", &c) {
        Variant::Float(value) => assert!((value - 1.125).abs() < 1e-12),
        other => panic!("DOLLARDE unexpected: {:?}", other),
    }
    match calc("=DOLLARFR(1.125,16)", &c) {
        Variant::Float(value) => assert!((value - 1.02).abs() < 1e-12),
        other => panic!("DOLLARFR unexpected: {:?}", other),
    }
    let cum_interest = match calc("=CUMIPMT(0.05,3,1000,1,2,0)", &c) {
        Variant::Float(value) => value,
        other => panic!("CUMIPMT unexpected: {:?}", other),
    };
    let cum_principal = match calc("=CUMPRINC(0.05,3,1000,1,2,0)", &c) {
        Variant::Float(value) => value,
        other => panic!("CUMPRINC unexpected: {:?}", other),
    };
    let pmt = match calc("=PMT(0.05,3,1000)", &c) {
        Variant::Float(value) => value,
        other => panic!("PMT unexpected: {:?}", other),
    };
    assert!((cum_interest + cum_principal - 2.0 * pmt).abs() < 1e-9);

    assert!(
        matches!(calc("=PDURATION(0.1,100,200)", &c), Variant::Float(value) if (value - 7.272540897341714).abs() < 1e-9)
    );
    assert!(
        matches!(calc("=PRICEDISC(1,181,0.1,100,2)", &c), Variant::Float(value) if (value - 95.0).abs() < 1e-9)
    );
    assert!(
        matches!(calc("=DISC(1,181,95,100,2)", &c), Variant::Float(value) if (value - 0.1).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=RECEIVED(1,181,95,0.1,2)", &c), Variant::Float(value) if (value - 100.0).abs() < 1e-9)
    );
    assert!(
        matches!(calc("=YIELDDISC(1,181,95,100,2)", &c), Variant::Float(value) if (value - (100.0 / 95.0 - 1.0) / 0.5).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=ACCRINTM(1,181,0.1,1000,2)", &c), Variant::Float(value) if (value - 50.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=ACCRINT(DATE(2020,1,15),DATE(2020,7,15),DATE(2020,3,1),0.08,100,2,0,1)", &c), Variant::Float(value) if (value - (4.0 * 46.0 / 180.0)).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=TBILLPRICE(1,181,0.1)", &c), Variant::Float(value) if (value - 95.0).abs() < 1e-9)
    );
    assert!(
        matches!(calc("=TBILLYIELD(1,181,95)", &c), Variant::Float(value) if (value - (10.0 / 95.0)).abs() < 1e-9)
    );
    assert!(
        matches!(calc("=TBILLEQ(1,181,0.1)", &c), Variant::Float(value) if (value - (36.5 / 342.0)).abs() < 1e-12)
    );
    assert_eq!(
        calc("=COUPDAYBS(DATE(2020,3,1),DATE(2021,1,15),2,0)", &c),
        Variant::Float(46.0)
    );
    assert_eq!(
        calc("=COUPDAYS(DATE(2020,3,1),DATE(2021,1,15),2,0)", &c),
        Variant::Float(180.0)
    );
    assert_eq!(
        calc("=COUPDAYSNC(DATE(2020,3,1),DATE(2021,1,15),2,0)", &c),
        Variant::Float(134.0)
    );
    assert_eq!(
        calc("=COUPNCD(DATE(2020,3,1),DATE(2021,1,15),2,0)", &c),
        Variant::Date(date_to_serial(2020, 7, 15))
    );
    assert_eq!(
        calc("=COUPPCD(DATE(2020,3,1),DATE(2021,1,15),2,0)", &c),
        Variant::Date(date_to_serial(2020, 1, 15))
    );
    assert_eq!(
        calc("=COUPNUM(DATE(2020,3,1),DATE(2021,1,15),2,0)", &c),
        Variant::Integer(2)
    );
    assert!(
        matches!(calc("=INTRATE(1,181,95,100,2)", &c), Variant::Float(value) if (value - (100.0 / 95.0 - 1.0) / 0.5).abs() < 1e-12)
    );
    // Less the half year of interest accrued before settlement.
    let price_mat = 108.0 / 1.05 - 4.0;
    assert!(
        matches!(calc("=PRICEMAT(DATE(2020,7,1),DATE(2021,1,1),DATE(2020,1,1),0.08,0.1,0)", &c), Variant::Float(value) if (value - price_mat).abs() < 1e-12)
    );
    assert!(
        matches!(calc(&format!("=YIELDMAT(DATE(2020,7,1),DATE(2021,1,1),DATE(2020,1,1),0.08,{price_mat},0)"), &c), Variant::Float(value) if (value - 0.1).abs() < 1e-12)
    );
    let duration = match calc("=DURATION(DATE(2020,3,1),DATE(2021,1,15),0.08,0.1,2,0)", &c) {
        Variant::Float(value) => value,
        other => panic!("DURATION unexpected: {:?}", other),
    };
    let mduration = match calc(
        "=MDURATION(DATE(2020,3,1),DATE(2021,1,15),0.08,0.1,2,0)",
        &c,
    ) {
        Variant::Float(value) => value,
        other => panic!("MDURATION unexpected: {:?}", other),
    };
    assert!(duration.is_finite() && duration > 0.0);
    assert!((mduration - duration / 1.05).abs() < 1e-12);
    let price = match calc(
        "=PRICE(DATE(2020,3,1),DATE(2021,1,15),0.08,0.1,100,2,0)",
        &c,
    ) {
        Variant::Float(value) => value,
        other => panic!("PRICE unexpected: {:?}", other),
    };
    assert!(price.is_finite() && price > 0.0);
    assert!(matches!(
        calc(
            &format!(
                "=YIELD(DATE(2020,3,1),DATE(2021,1,15),0.08,{price},100,2,0)"
            ),
            &c
        ),
        Variant::Float(value) if (value - 0.1).abs() < 1e-10
    ));
    let odd_first_price = match calc(
        "=ODDFPRICE(DATE(2024,2,1),DATE(2025,1,1),DATE(2024,1,1),DATE(2024,7,1),0.08,0.1,100,2,0)",
        &c,
    ) {
        Variant::Float(value) => value,
        other => panic!("ODDFPRICE unexpected: {:?}", other),
    };
    assert!(odd_first_price.is_finite() && odd_first_price > 0.0);
    assert!(matches!(
        calc(
            &format!(
                "=ODDFYIELD(DATE(2024,2,1),DATE(2025,1,1),DATE(2024,1,1),DATE(2024,7,1),0.08,{odd_first_price},100,2,0)"
            ),
            &c
        ),
        Variant::Float(value) if (value - 0.1).abs() < 1e-9
    ));
    let odd_last_price = match calc(
        "=ODDLPRICE(DATE(2024,8,1),DATE(2025,3,1),DATE(2024,7,1),0.08,0.1,100,2,0)",
        &c,
    ) {
        Variant::Float(value) => value,
        other => panic!("ODDLPRICE unexpected: {:?}", other),
    };
    assert!(odd_last_price.is_finite() && odd_last_price > 0.0);
    assert!(matches!(
        calc(
            &format!(
                "=ODDLYIELD(DATE(2024,8,1),DATE(2025,3,1),DATE(2024,7,1),0.08,{odd_last_price},100,2,0)"
            ),
            &c
        ),
        Variant::Float(value) if (value - 0.1).abs() < 1e-9
    ));
    assert!(
        matches!(calc("=AMORLINC(1000,DATE(2020,1,1),DATE(2020,7,1),0,0,0.2,0)", &c), Variant::Float(value) if (value - 100.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=AMORLINC(1000,DATE(2020,1,1),DATE(2020,7,1),0,1,0.2,0)", &c), Variant::Float(value) if (value - 200.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=AMORLINC(1000,DATE(2020,1,1),DATE(2020,7,1),0,5,0.2,0)", &c), Variant::Float(value) if (value - 100.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=AMORDEGRC(1000,DATE(2020,1,1),DATE(2020,7,1),0,0,0.2,0)", &c), Variant::Float(value) if (value - 200.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=AMORDEGRC(1000,DATE(2020,1,1),DATE(2020,7,1),0,1,0.2,0)", &c), Variant::Float(value) if (value - 320.0).abs() < 1e-12)
    );
}

#[test]
fn test_weeknum_isoweeknum() {
    let c = CellMap::new();
    // ISOWEEKNUM
    // Jan 4, 2016 (Mon) = ISO week 1 of 2016
    assert_eq!(calc("=ISOWEEKNUM(DATE(2016,1,4))", &c), Variant::Integer(1));
    // Jan 1, 2016 (Fri) = ISO week 53 of 2015
    assert_eq!(
        calc("=ISOWEEKNUM(DATE(2016,1,1))", &c),
        Variant::Integer(53)
    );
    // Dec 31, 2018 (Mon) = ISO week 1 of 2019
    assert_eq!(
        calc("=ISOWEEKNUM(DATE(2018,12,31))", &c),
        Variant::Integer(1)
    );
    // Dec 28, 2015 (Mon) = ISO week 53 of 2015
    assert_eq!(
        calc("=ISOWEEKNUM(DATE(2015,12,28))", &c),
        Variant::Integer(53)
    );
    // WEEKNUM type 1 (Sun-start); Jan 1, 2023 = Sunday
    assert_eq!(calc("=WEEKNUM(DATE(2023,1,1))", &c), Variant::Integer(1));
    assert_eq!(calc("=WEEKNUM(DATE(2023,1,7))", &c), Variant::Integer(1)); // Sat still w1
    assert_eq!(calc("=WEEKNUM(DATE(2023,1,8))", &c), Variant::Integer(2)); // next Sunday
    // WEEKNUM type 2 (Mon-start)
    assert_eq!(calc("=WEEKNUM(DATE(2023,1,1),2)", &c), Variant::Integer(1)); // Sun in w1
    assert_eq!(calc("=WEEKNUM(DATE(2023,1,2),2)", &c), Variant::Integer(2)); // Mon starts w2
    // WEEKNUM type 21 = ISOWEEKNUM
    assert_eq!(
        calc("=WEEKNUM(DATE(2016,1,1),21)", &c),
        Variant::Integer(53)
    );
    assert_eq!(calc("=WEEKNUM(DATE(2016,1,4),21)", &c), Variant::Integer(1));
}

#[test]
fn test_rept_numbervalue() {
    let c = CellMap::new();
    // REPT
    assert_eq!(calc("=REPT(\"ab\",3)", &c), Variant::Str("ababab".into()));
    assert_eq!(calc("=REPT(\"x\",0)", &c), Variant::Str("".into()));
    assert_eq!(
        calc("=REPT(\"x\",-1)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(calc("=REPT(\"hi\",1.9)", &c), Variant::Str("hi".into())); // truncate

    // NUMBERVALUE — default separators
    assert_eq!(
        calc("=NUMBERVALUE(\"1234.56\")", &c),
        Variant::Float(1234.56)
    );
    match calc("=NUMBERVALUE(\"1,234.56\")", &c) {
        Variant::Float(f) => assert!((f - 1234.56).abs() < 1e-9),
        other => panic!("NUMBERVALUE unexpected: {:?}", other),
    }
    assert_eq!(calc("=NUMBERVALUE(\"\")", &c), Variant::Integer(0));
    assert_eq!(
        calc("=NUMBERVALUE(\"abc\")", &c),
        Variant::Error(ExcelError::Value)
    );
    // European locale: decimal=",", group="."
    match calc("=NUMBERVALUE(\"1.234,56\",\",\",\".\")", &c) {
        Variant::Float(f) => assert!((f - 1234.56).abs() < 1e-9),
        other => panic!("NUMBERVALUE EU unexpected: {:?}", other),
    }
    // Whole number
    assert_eq!(calc("=NUMBERVALUE(\"42\")", &c), Variant::Integer(42));
    // Invalid: same separator
    assert_eq!(
        calc("=NUMBERVALUE(\"1.2\",\".\",\".\")", &c),
        Variant::Error(ExcelError::Value)
    );
}

#[test]
fn test_lookup_info_functions() {
    let c = CellMap::new();

    // NA
    assert_eq!(calc("=NA()", &c), Variant::Error(ExcelError::NA));

    // N
    assert_eq!(calc("=N(42)", &c), Variant::Integer(42));
    assert_eq!(calc("=N(TRUE)", &c), Variant::Integer(1));
    assert_eq!(calc("=N(FALSE)", &c), Variant::Integer(0));
    assert_eq!(calc("=N(\"abc\")", &c), Variant::Integer(0));

    // TYPE
    assert_eq!(calc("=TYPE(1)", &c), Variant::Integer(1));
    assert_eq!(calc("=TYPE(1.5)", &c), Variant::Integer(1));
    assert_eq!(calc("=TYPE(\"text\")", &c), Variant::Integer(2));
    assert_eq!(calc("=TYPE(TRUE)", &c), Variant::Integer(4));

    // ERROR.TYPE
    assert_eq!(calc("=ERROR.TYPE(1/0)", &c), Variant::Integer(2)); // #DIV/0! = 2
    assert_eq!(calc("=ERROR.TYPE(NA())", &c), Variant::Integer(7)); // #N/A = 7
    assert_eq!(calc("=ERROR.TYPE(42)", &c), Variant::Error(ExcelError::NA)); // not an error

    // External-service worksheet functions are recognized but remain
    // headless-safe and fail closed without evaluating external inputs.
    assert_eq!(
        calc("=WEBSERVICE(\"https://example.invalid\")", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=CUBESETCOUNT(\"local-cube\")", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(
        calc("=TRANSLATE(\"hello\",\"en\",\"EN\")", &c),
        Variant::Str("hello".into())
    );
    assert_eq!(
        calc("=TRANSLATE(\"hello\",\"en\",\"ja\")", &c),
        Variant::Error(ExcelError::NA)
    );

    // FORMULATEXT
    let mut cf = cells_from(&[((1, 1), Variant::Integer(10))]);
    cf.insert(
        (2, 1),
        CellContent {
            formula: Some("=A1*2".into()),
            value: Variant::Integer(20),
        },
    );
    assert_eq!(
        calc("=FORMULATEXT(A1)", &cf),
        Variant::Error(ExcelError::NA)
    ); // no formula
    assert_eq!(calc("=FORMULATEXT(A2)", &cf), Variant::Str("=A1*2".into()));

    // CELL
    let cv = cells_from(&[
        ((3, 2), Variant::Str("hello".into())),
        ((4, 2), Variant::Integer(99)),
    ]);
    assert_eq!(calc("=CELL(\"row\",B3)", &cv), Variant::Integer(3));
    assert_eq!(calc("=CELL(\"col\",B3)", &cv), Variant::Integer(2));
    assert_eq!(
        calc("=CELL(\"address\",B3)", &cv),
        Variant::Str("$B$3".into())
    );
    assert_eq!(calc("=CELL(\"type\",B3)", &cv), Variant::Str("l".into())); // Str = label
    assert_eq!(calc("=CELL(\"type\",B4)", &cv), Variant::Str("v".into())); // number = value
    assert_eq!(calc("=CELL(\"contents\",B4)", &cv), Variant::Integer(99));
    assert_eq!(calc("=CELL(\"filename\",B3)", &cv), Variant::Str("".into()));
    assert_eq!(calc("=CELL(\"width\",B3)", &cv), Variant::Integer(8));

    // col_to_letter helper: col 1=A, 26=Z, 27=AA
    assert_eq!(col_to_letter(1), "A");
    assert_eq!(col_to_letter(26), "Z");
    assert_eq!(col_to_letter(27), "AA");
    assert_eq!(col_to_letter(28), "AB");
}

#[test]
fn test_bug_fixes() {
    let c = CellMap::new();
    // Fix 1: partial_cmp NaN safety — sort_by now uses unwrap_or(Equal)
    let c_nums = cells_from(&[
        ((1, 1), Variant::Integer(3)),
        ((2, 1), Variant::Integer(1)),
        ((3, 1), Variant::Integer(2)),
    ]);
    assert_eq!(calc("=MEDIAN(A1:A3)", &c_nums), Variant::Integer(2));
    assert_eq!(calc("=LARGE(A1:A3,1)", &c_nums), Variant::Integer(3));
    assert_eq!(calc("=SMALL(A1:A3,1)", &c_nums), Variant::Integer(1));

    // Fix 2: LCM overflow → #NUM!
    let large = cells_from(&[
        ((1, 1), Variant::Integer(4611686018427387903i64)), // 2^62-1
        ((2, 1), Variant::Integer(5)),
    ]);
    assert_eq!(calc("=LCM(A1,A2)", &large), Variant::Error(ExcelError::Num));
    // Normal LCM still works
    assert_eq!(calc("=LCM(4,6)", &c), Variant::Integer(12));

    // Fix 3: Huge range → error (size limit)
    // Not easily testable without a giant formula, but confirmed via code review

    // Fix 4: IPMT/PPMT with fractional per → #VALUE!
    assert_eq!(
        calc("=IPMT(0.05,1.9,10,1000)", &c),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=PPMT(0.05,1.9,10,1000)", &c),
        Variant::Error(ExcelError::Value)
    );
    // Integer per still works
    match calc("=IPMT(0.05,1,3,1000)", &c) {
        Variant::Float(f) => assert!((f + 50.0).abs() < 0.01),
        other => panic!("IPMT unexpected: {:?}", other),
    }

    // Fix 5: "<>text" criteria now correctly does string inequality
    let cs = cells_from(&[
        ((1, 1), Variant::Str("apple".into())),
        ((2, 1), Variant::Str("banana".into())),
        ((3, 1), Variant::Str("apple".into())),
    ]);
    // COUNTIF with "<>apple" should count non-apple cells → 1
    assert_eq!(
        calc("=COUNTIF(A1:A3,\"<>apple\")", &cs),
        Variant::Integer(1)
    );
    // COUNTIF with "<>5" (numeric NE) should work for numeric cells
    let cn = cells_from(&[
        ((1, 1), Variant::Integer(3)),
        ((2, 1), Variant::Integer(5)),
        ((3, 1), Variant::Integer(7)),
    ]);
    assert_eq!(calc("=COUNTIF(A1:A3,\"<>5\")", &cn), Variant::Integer(2));
}

#[test]
fn test_math_combinatorics() {
    let c = CellMap::new();
    // FACT
    assert_eq!(calc("=FACT(0)", &c), Variant::Integer(1));
    assert_eq!(calc("=FACT(5)", &c), Variant::Integer(120));
    assert_eq!(calc("=FACT(10)", &c), Variant::Integer(3628800));
    assert_eq!(calc("=FACT(-1)", &c), Variant::Error(ExcelError::Num));
    // PERMUT
    assert_eq!(calc("=PERMUT(5,2)", &c), Variant::Integer(20));
    assert_eq!(calc("=PERMUT(5,0)", &c), Variant::Integer(1));
    assert_eq!(calc("=PERMUTATIONA(3,2)", &c), Variant::Integer(9));
    // GCD
    assert_eq!(calc("=GCD(12,8)", &c), Variant::Integer(4));
    assert_eq!(calc("=GCD(0,5)", &c), Variant::Integer(5));
    // LCM
    assert_eq!(calc("=LCM(4,6)", &c), Variant::Integer(12));
    assert_eq!(calc("=LCM(3,0)", &c), Variant::Integer(0));
    // QUOTIENT
    assert_eq!(calc("=QUOTIENT(10,3)", &c), Variant::Integer(3));
    assert_eq!(calc("=QUOTIENT(-10,3)", &c), Variant::Integer(-3));
    assert_eq!(
        calc("=QUOTIENT(10,0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
    // SIGN
    assert_eq!(calc("=SIGN(5)", &c), Variant::Integer(1));
    assert_eq!(calc("=SIGN(-3)", &c), Variant::Integer(-1));
    assert_eq!(calc("=SIGN(0)", &c), Variant::Integer(0));
    assert_eq!(calc("=SLN(1000,100,5)", &c), Variant::Float(180.0));
    assert_eq!(calc("=SYD(1000,100,5,1)", &c), Variant::Float(300.0));
    assert_eq!(calc("=DDB(1000,100,5,1)", &c), Variant::Float(400.0));
    assert_eq!(
        calc("=VDB(1000,100,5,0,1,2,TRUE)", &c),
        Variant::Float(400.0)
    );
    assert_eq!(
        calc("=VDB(1000,100,5,0,1,2,FALSE)", &c),
        Variant::Float(400.0)
    );
    assert_eq!(
        calc("=VDB(1000,100,5,2,1)", &c),
        Variant::Error(ExcelError::Num)
    );
    assert!(matches!(calc("=DB(1000,100,5,1)", &c), Variant::Float(v) if (v - 369.0).abs() < 1.0));
    match calc("=EFFECT(0.1,4)", &c) {
        Variant::Float(v) => assert!((v - 0.10381289).abs() < 1e-7),
        other => panic!("EFFECT: {:?}", other),
    }
    match calc("=NOMINAL(0.10381289,4)", &c) {
        Variant::Float(v) => assert!((v - 0.1).abs() < 1e-7),
        other => panic!("NOMINAL: {:?}", other),
    }
    match calc("=RRI(5,100,150)", &c) {
        Variant::Float(v) => assert!((v - 0.08447177).abs() < 1e-7),
        other => panic!("RRI: {:?}", other),
    }
    assert_eq!(
        calc("=SLN(1000,100,0)", &c),
        Variant::Error(ExcelError::DivZero)
    );
}

#[test]
fn test_regression_array_functions() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(2)),
        ((2, 1), Variant::Integer(4)),
        ((3, 1), Variant::Integer(6)),
        ((1, 2), Variant::Integer(1)),
        ((2, 2), Variant::Integer(2)),
        ((3, 2), Variant::Integer(3)),
        ((1, 3), Variant::Integer(4)),
        ((2, 3), Variant::Integer(5)),
        ((1, 4), Variant::Integer(2)),
        ((2, 4), Variant::Integer(4)),
        ((3, 4), Variant::Integer(8)),
        ((1, 5), Variant::Integer(1)),
        ((2, 5), Variant::Integer(2)),
        ((3, 5), Variant::Integer(3)),
        ((1, 6), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=TREND(A1:A3,B1:B3,C1:C2)", &c),
        Variant::Array(vec![Variant::Integer(8), Variant::Integer(10)].into())
    );
    assert_eq!(
        calc("=LINEST(A1:A3,B1:B3)", &c),
        Variant::Array(vec![Variant::Integer(2), Variant::Integer(0)].into())
    );
    match calc("=LINEST(A1:A3,B1:B3,TRUE,TRUE)", &c) {
        Variant::Array(values) => {
            assert_eq!(values.len(), 10);
            assert_eq!(values[0], Variant::Integer(2));
            assert_eq!(values[1], Variant::Integer(0));
            assert_eq!(values[7], Variant::Integer(1));
        }
        other => panic!("LINEST stats unexpected: {:?}", other),
    }
    let multivariate = cells_from(&[
        ((1, 7), Variant::Integer(10)),
        ((2, 7), Variant::Integer(12)),
        ((3, 7), Variant::Integer(13)),
        ((4, 7), Variant::Integer(15)),
        ((5, 7), Variant::Integer(14)),
        ((6, 7), Variant::Integer(16)),
        ((1, 8), Variant::Integer(1)),
        ((2, 8), Variant::Integer(2)),
        ((3, 8), Variant::Integer(1)),
        ((4, 8), Variant::Integer(2)),
        ((5, 8), Variant::Integer(3)),
        ((6, 8), Variant::Integer(1)),
        ((1, 9), Variant::Integer(1)),
        ((2, 9), Variant::Integer(1)),
        ((3, 9), Variant::Integer(2)),
        ((4, 9), Variant::Integer(2)),
        ((5, 9), Variant::Integer(1)),
        ((6, 9), Variant::Integer(3)),
    ]);
    match calc("=LINEST(G1:G6,H1:I6)", &multivariate) {
        Variant::Array(values) => {
            assert_eq!(values.len(), 3);
            for (value, expected) in values.iter().zip([3.0, 2.0, 5.0]) {
                assert!((as_f64(value).unwrap() - expected).abs() < 1e-9);
            }
        }
        other => panic!("multivariate LINEST unexpected: {:?}", other),
    }
    match calc("=INDEX(LINEST(G1:G6,H1:I6),1,1)", &multivariate) {
        Variant::Integer(value) => assert_eq!(value, 3),
        Variant::Float(value) => assert!((value - 3.0).abs() < 1e-9),
        other => panic!("LINEST INDEX projection unexpected: {:?}", other),
    }
    match calc("=LINEST(G1:G6,H1:I6,TRUE,TRUE)", &multivariate) {
        Variant::Array(values) => {
            assert_eq!(values.len(), 15);
            for (value, expected) in values.iter().take(3).zip([3.0, 2.0, 5.0]) {
                assert!((as_f64(value).unwrap() - expected).abs() < 1e-9);
            }
            assert!((as_f64(&values[6]).unwrap() - 1.0).abs() < 1e-9);
        }
        other => panic!("multivariate LINEST stats unexpected: {:?}", other),
    }
    match calc("=INDEX(LINEST(G1:G6,H1:I6,TRUE,TRUE),3,1)", &multivariate) {
        Variant::Integer(value) => assert_eq!(value, 1),
        Variant::Float(value) => assert!((value - 1.0).abs() < 1e-9),
        other => panic!("LINEST stats INDEX projection unexpected: {:?}", other),
    }
    match calc("=LOGEST(G1:G6,H1:I6)", &multivariate) {
        Variant::Array(values) => {
            assert_eq!(values.len(), 3);
            assert!(
                values
                    .iter()
                    .all(|value| as_f64(value).is_some_and(f64::is_finite))
            );
        }
        other => panic!("multivariate LOGEST unexpected: {:?}", other),
    }
    match calc("=TREND(G1:G6,H1:I6,H1:I2)", &multivariate) {
        Variant::Array(values) => {
            assert_eq!(values.len(), 2);
            assert!((as_f64(&values[0]).unwrap() - 10.0).abs() < 1e-9);
            assert!((as_f64(&values[1]).unwrap() - 12.0).abs() < 1e-9);
        }
        other => panic!("multivariate TREND unexpected: {:?}", other),
    }
    let growth_multi = cells_from(&[
        ((1, 1), Variant::Float(1.3_f64.exp())),
        ((2, 1), Variant::Float(1.4_f64.exp())),
        ((3, 1), Variant::Float(1.5_f64.exp())),
        ((4, 1), Variant::Float(1.6_f64.exp())),
        ((5, 1), Variant::Float(1.5_f64.exp())),
        ((6, 1), Variant::Float(1.7_f64.exp())),
        ((1, 2), Variant::Integer(1)),
        ((2, 2), Variant::Integer(2)),
        ((3, 2), Variant::Integer(1)),
        ((4, 2), Variant::Integer(2)),
        ((5, 2), Variant::Integer(3)),
        ((6, 2), Variant::Integer(1)),
        ((1, 3), Variant::Integer(1)),
        ((2, 3), Variant::Integer(1)),
        ((3, 3), Variant::Integer(2)),
        ((4, 3), Variant::Integer(2)),
        ((5, 3), Variant::Integer(1)),
        ((6, 3), Variant::Integer(3)),
    ]);
    match calc("=GROWTH(A1:A6,B1:C6,B1:C2)", &growth_multi) {
        Variant::Array(values) => {
            assert_eq!(values.len(), 2);
            assert!((as_f64(&values[0]).unwrap() - 1.3_f64.exp()).abs() < 1e-9);
            assert!((as_f64(&values[1]).unwrap() - 1.4_f64.exp()).abs() < 1e-9);
        }
        other => panic!("multivariate GROWTH unexpected: {:?}", other),
    }
    match calc("=GROWTH(D1:D3,E1:E3,F1:F1)", &c) {
        Variant::Array(values) => match values.as_slice() {
            [Variant::Float(value)] => assert!((*value - 16.0).abs() < 1e-9),
            other => panic!("GROWTH values unexpected: {:?}", other),
        },
        other => panic!("GROWTH result unexpected: {:?}", other),
    }
    match calc("=LOGEST(D1:D3,E1:E3)", &c) {
        Variant::Array(values) => match values.as_slice() {
            [Variant::Float(base), Variant::Float(factor)] => {
                assert!((*base - 2.0).abs() < 1e-9);
                assert!((*factor - 1.0).abs() < 1e-9);
            }
            other => panic!("LOGEST values unexpected: {:?}", other),
        },
        other => panic!("LOGEST result unexpected: {:?}", other),
    }
}

#[test]
fn test_prob_function() {
    let c = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((4, 1), Variant::Integer(4)),
        ((1, 2), Variant::Float(0.1)),
        ((2, 2), Variant::Float(0.2)),
        ((3, 2), Variant::Float(0.3)),
        ((4, 2), Variant::Float(0.4)),
    ]);
    assert_eq!(calc("=PROB(A1:A4,B1:B4,2,3)", &c), Variant::Float(0.5));
    assert_eq!(calc("=PROB(A1:A4,B1:B4,2)", &c), Variant::Float(0.2));
    assert!(evaluate(&fparse("=PROB(A1:A4,B1:B4,4,2)").unwrap(), &c).is_err());
}

#[test]
fn test_statistical_extended() {
    // CORREL
    let c = cells_from(&[
        ((1, 1), Variant::Float(1.0)),
        ((1, 2), Variant::Float(2.0)),
        ((2, 1), Variant::Float(2.0)),
        ((2, 2), Variant::Float(4.0)),
        ((3, 1), Variant::Float(3.0)),
        ((3, 2), Variant::Float(6.0)),
    ]);
    match calc("=CORREL(A1:A3,B1:B3)", &c) {
        Variant::Float(f) => assert!((f - 1.0).abs() < 1e-9),
        other => panic!("CORREL: {:?}", other),
    }
    match calc("=PEARSON(A1:A3,B1:B3)", &c) {
        Variant::Float(f) => assert!((f - 1.0).abs() < 1e-9),
        other => panic!("PEARSON: {:?}", other),
    }
    match calc("=CORREL(SEQUENCE(3),SEQUENCE(3))", &c) {
        Variant::Float(f) => assert!((f - 1.0).abs() < 1e-9),
        other => panic!("CORREL dynamic array: {:?}", other),
    }
    match calc("=COVARIANCE.P(SEQUENCE(3),SEQUENCE(3))", &c) {
        Variant::Float(f) => assert!((f - (2.0 / 3.0)).abs() < 1e-9),
        other => panic!("COVARIANCE.P dynamic array: {:?}", other),
    }
    match calc("=SLOPE(B1:B3,A1:A3)", &c) {
        Variant::Float(f) => assert!((f - 2.0).abs() < 1e-9),
        other => panic!("SLOPE: {:?}", other),
    }
    match calc("=INTERCEPT(B1:B3,A1:A3)", &c) {
        Variant::Float(f) => assert!(f.abs() < 1e-9),
        other => panic!("INTERCEPT: {:?}", other),
    }
    match calc("=RSQ(B1:B3,A1:A3)", &c) {
        Variant::Float(f) => assert!((f - 1.0).abs() < 1e-9),
        other => panic!("RSQ: {:?}", other),
    }
    match calc("=FORECAST.LINEAR(4,B1:B3,A1:A3)", &c) {
        Variant::Float(f) => assert!((f - 8.0).abs() < 1e-9),
        other => panic!("FORECAST.LINEAR: {:?}", other),
    }
    let ets = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((4, 1), Variant::Integer(4)),
        ((1, 2), Variant::Integer(10)),
        ((2, 2), Variant::Integer(20)),
        ((3, 2), Variant::Integer(10)),
        ((4, 2), Variant::Integer(20)),
    ]);
    assert_eq!(
        calc("=FORECAST.ETS.SEASONALITY(B1:B4,A1:A4)", &ets),
        Variant::Integer(2)
    );
    assert_eq!(
        calc("=FORECAST.ETS(5,B1:B4,A1:A4)", &ets),
        Variant::Float(10.0)
    );
    assert_eq!(
        calc("=FORECAST.ETS(5,B1:B4,A1:A4,0)", &ets),
        Variant::Float(20.0)
    );
    match calc("=FORECAST.ETS.CONFINT(5,B1:B4,A1:A4)", &ets) {
        Variant::Float(value) => assert!(value.is_finite() && value >= 0.0),
        other => panic!("FORECAST.ETS.CONFINT: {:?}", other),
    }
    assert_eq!(
        calc("=FORECAST.ETS.STAT(B1:B4,A1:A4,8)", &ets),
        Variant::Float(1.0)
    );
    match calc("=FORECAST.ETS.STAT(B1:B4,A1:A4,7,0)", &ets) {
        Variant::Float(value) => assert!(value.is_finite() && value > 0.0),
        other => panic!("FORECAST.ETS.STAT: {:?}", other),
    }
    // MASE, SMAPE and MAE, with and without seasonality.
    for stat in ["4", "5", "6", "4,0", "5,0", "6,0"] {
        match calc(&format!("=FORECAST.ETS.STAT(B1:B4,A1:A4,{stat})"), &ets) {
            Variant::Float(value) => assert!(value.is_finite() && value >= 0.0, "{stat}"),
            other => panic!("FORECAST.ETS.STAT {stat}: {:?}", other),
        }
    }
    match calc("=STEYX(B1:B3,A1:A3)", &c) {
        Variant::Float(f) => assert!(f.abs() < 1e-9),
        other => panic!("STEYX: {:?}", other),
    }
    // COVARIANCE.P
    let c2 = cells_from(&[
        ((1, 1), Variant::Float(2.0)),
        ((1, 2), Variant::Float(4.0)),
        ((2, 1), Variant::Float(4.0)),
        ((2, 2), Variant::Float(6.0)),
    ]);
    // cov_p = ((2-3)*(4-5) + (4-3)*(6-5)) / 2 = 1.0
    match calc("=COVARIANCE.P(A1:A2,B1:B2)", &c2) {
        Variant::Float(f) => assert!((f - 1.0).abs() < 1e-9),
        other => panic!("COVARIANCE.P: {:?}", other),
    }
    // NORM.DIST (cumulative)
    let cn = CellMap::new();
    match calc("=NORM.DIST(0,0,1,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.5).abs() < 1e-6),
        other => panic!("NORM.DIST CDF: {:?}", other),
    }
    match calc("=NORM.DIST(1.96,0,1,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.975).abs() < 0.001),
        other => panic!("NORM.DIST 1.96: {:?}", other),
    }
    // NORM.DIST (PDF)
    match calc("=NORM.DIST(0,0,1,FALSE)", &cn) {
        Variant::Float(f) => assert!((f - 0.39894).abs() < 1e-4),
        other => panic!("NORM.DIST PDF: {:?}", other),
    }
    // NORM.INV
    match calc("=NORM.INV(0.975,0,1)", &cn) {
        Variant::Float(f) => assert!((f - 1.96).abs() < 0.001),
        other => panic!("NORM.INV: {:?}", other),
    }
    // T.DIST (cumulative) — t=0 should give 0.5
    match calc("=T.DIST(0,10,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.5).abs() < 1e-6),
        other => panic!("T.DIST(0): {:?}", other),
    }
    // T.DIST: t(10) 97.5th percentile ≈ 2.228
    match calc("=T.DIST(2.228,10,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.975).abs() < 0.001),
        other => panic!("T.DIST df=10: {:?}", other),
    }
    match calc("=T.DIST.2T(2.228,10)", &cn) {
        Variant::Float(f) => assert!((f - 0.05).abs() < 0.001),
        other => panic!("T.DIST.2T: {:?}", other),
    }
    match calc("=T.DIST.RT(2.228,10)", &cn) {
        Variant::Float(f) => assert!((f - 0.025).abs() < 0.001),
        other => panic!("T.DIST.RT: {:?}", other),
    }
    match calc("=T.INV(0.975,10)", &cn) {
        Variant::Float(f) => assert!((f - 2.228).abs() < 0.002),
        other => panic!("T.INV: {:?}", other),
    }
    match calc("=T.INV.2T(0.05,10)", &cn) {
        Variant::Float(f) => assert!((f - 2.228).abs() < 0.002),
        other => panic!("T.INV.2T: {:?}", other),
    }
    match calc("=TDIST(2.228,10,2)", &cn) {
        Variant::Float(f) => assert!((f - 0.05).abs() < 0.001),
        other => panic!("TDIST: {:?}", other),
    }
    match calc("=TINV(0.05,10)", &cn) {
        Variant::Float(f) => assert!((f - 2.228).abs() < 0.002),
        other => panic!("TINV: {:?}", other),
    }
    match calc("=GAMMA(5)", &cn) {
        Variant::Float(f) => assert!((f - 24.0).abs() < 1e-6),
        other => panic!("GAMMA: {:?}", other),
    }
    match calc("=GAMMALN(5)", &cn) {
        Variant::Float(f) => assert!((f - 24.0_f64.ln()).abs() < 1e-9),
        other => panic!("GAMMALN: {:?}", other),
    }
    assert_eq!(
        calc("=GAMMADIST(1,2,1,TRUE)", &cn),
        calc("=GAMMA.DIST(1,2,1,TRUE)", &cn)
    );
    assert_eq!(calc("=CRITBINOM(10,0.5,0.5)", &cn), Variant::Integer(5));
    assert_eq!(
        calc("=CHIINV(0.5,2)", &cn),
        calc("=CHISQ.INV.RT(0.5,2)", &cn)
    );
    assert_eq!(calc("=FINV(0.5,1,1)", &cn), calc("=F.INV.RT(0.5,1,1)", &cn));
    match calc("=BETA.DIST(0.5,2,2,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.5).abs() < 1e-9),
        other => panic!("BETA.DIST CDF: {:?}", other),
    }
    match calc("=BETA.DIST(0.5,2,2,FALSE)", &cn) {
        Variant::Float(f) => assert!((f - 1.5).abs() < 1e-6),
        other => panic!("BETA.DIST PDF: {:?}", other),
    }
    match calc("=BETA.INV(0.5,2,2)", &cn) {
        Variant::Float(f) => assert!((f - 0.5).abs() < 1e-8),
        other => panic!("BETA.INV: {:?}", other),
    }
    match calc("=CHISQ.DIST(2,2,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.6321205588).abs() < 1e-6),
        other => panic!("CHISQ.DIST CDF: {:?}", other),
    }
    match calc("=F.DIST(1,1,1,TRUE)", &cn) {
        Variant::Float(f) => assert!((f - 0.5).abs() < 1e-6),
        other => panic!("F.DIST CDF: {:?}", other),
    }
    let ftest_cells = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(4)),
        ((4, 1), Variant::Integer(8)),
    ]);
    match calc("=FTEST(A1:A4,A1:A4)", &ftest_cells) {
        Variant::Float(value) => assert!((value - 1.0).abs() < 1e-12),
        other => panic!("FTEST: {:?}", other),
    }
    match calc("=F.TEST(A1:A4,A1:A4)", &ftest_cells) {
        Variant::Float(value) => assert!((value - 1.0).abs() < 1e-12),
        other => panic!("F.TEST: {:?}", other),
    }
}

#[test]
fn test_bahttext() {
    let c = CellMap::new();
    assert_eq!(
        calc("=BAHTTEXT(1234.56)", &c),
        Variant::Str("หนึ่งพันสองร้อยสามสิบสี่บาทห้าสิบหกสตางค์".into())
    );
    assert_eq!(
        calc("=BAHTTEXT(1000000)", &c),
        Variant::Str("หนึ่งล้านบาทถ้วน".into())
    );
    assert_eq!(
        calc("=BAHTTEXT(-0.25)", &c),
        Variant::Str("ลบศูนย์บาทยี่สิบห้าสตางค์".into())
    );
}

#[test]
fn test_randarray() {
    let c = CellMap::new();
    // RANDARRAY(3) → 3 floats, all in [0, 1)
    let result = calc("=RANDARRAY(3)", &c);
    if let Variant::Array(arr) = result {
        assert_eq!(arr.len(), 3);
        for v in &arr {
            if let Variant::Float(f) = v {
                assert!(*f >= 0.0 && *f < 1.0, "out of [0,1): {}", f);
            } else {
                panic!("expected Float, got {:?}", v);
            }
        }
    } else {
        panic!("expected Array");
    }

    // RANDARRAY(2, 3) → 6 elements
    let result2 = calc("=RANDARRAY(2, 3)", &c);
    if let Variant::Array(arr) = result2 {
        assert_eq!(arr.len(), 6);
    } else {
        panic!("expected Array");
    }

    // RANDARRAY(5, 1, 1, 10, TRUE) → integers in [1, 10]
    let result3 = calc("=RANDARRAY(5, 1, 1, 10, TRUE)", &c);
    if let Variant::Array(arr) = result3 {
        assert_eq!(arr.len(), 5);
        for v in &arr {
            let n = match v {
                Variant::Integer(i) => *i as f64,
                Variant::Float(f) => *f,
                other => panic!("expected numeric, got {:?}", other),
            };
            assert!((1.0..=10.0).contains(&n), "out of [1,10]: {}", n);
        }
    } else {
        panic!("expected Array");
    }
    assert!(evaluate(&fparse("=RANDARRAY(2.5)").unwrap(), &c).is_err());
    assert!(evaluate(&fparse("=RANDARRAY(0,2)").unwrap(), &c).is_err());
}

#[test]
fn test_day_count_functions() {
    let cells = CellMap::new();
    assert_eq!(
        calc("=DAYS360(DATE(2020,1,1),DATE(2020,7,1))", &cells),
        Variant::Integer(180)
    );
    assert_eq!(
        calc("=DAYS360(DATE(2020,2,29),DATE(2020,3,31))", &cells),
        Variant::Integer(30)
    );
    assert_eq!(
        calc("=DAYS360(DATE(2020,2,29),DATE(2020,3,31),TRUE)", &cells),
        Variant::Integer(31)
    );
    match calc("=YEARFRAC(DATE(2020,1,1),DATE(2020,12,31),1)", &cells) {
        Variant::Float(f) => assert!((f - 365.0 / 366.0).abs() < 1e-12),
        other => panic!("YEARFRAC actual/actual: {:?}", other),
    }
    match calc("=YEARFRAC(DATE(2020,1,1),DATE(2021,1,1),3)", &cells) {
        Variant::Float(f) => assert!((f - 366.0 / 365.0).abs() < 1e-12),
        other => panic!("YEARFRAC actual/365: {:?}", other),
    }
    assert_eq!(
        calc("=YEARFRAC(DATE(2020,1,1),DATE(2020,1,2),9)", &cells),
        Variant::Error(ExcelError::Num)
    );
}

#[test]
fn test_matrix_functions() {
    let cells = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(2)),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Integer(4)),
    ]);
    assert_eq!(
        calc("=MUNIT(2)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(0),
                Variant::Integer(0),
                Variant::Integer(1),
            ]
            .into()
        )
    );
    assert_eq!(calc("=MDETERM(A1:B2)", &cells), Variant::Integer(-2));
    assert_eq!(
        calc("=MMULT(A1:B2,MUNIT(2))", &cells),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(4),
            ]
            .into()
        )
    );
    match calc("=MINVERSE(A1:B2)", &cells) {
        Variant::Array(values) => {
            assert!((to_float(&values[0]).unwrap() + 2.0).abs() < 1e-9);
            assert!((to_float(&values[1]).unwrap() - 1.0).abs() < 1e-9);
            assert!((to_float(&values[2]).unwrap() - 1.5).abs() < 1e-9);
            assert!((to_float(&values[3]).unwrap() + 0.5).abs() < 1e-9);
        }
        other => panic!("MINVERSE: {:?}", other),
    }
    assert_eq!(calc("=MINVERSE(MUNIT(1))", &cells), Variant::Integer(1));
}

#[test]
fn test_text_and_base_conversion_functions() {
    let cells = CellMap::new();
    assert_eq!(
        calc("=CLEAN(\"a\"&CHAR(10)&\"b\")", &cells),
        Variant::Str("ab".into())
    );
    assert_eq!(calc("=T(\"text\")", &cells), Variant::Str("text".into()));
    assert_eq!(calc("=T(42)", &cells), Variant::Str(String::new().into()));
    assert_eq!(
        calc("=FIXED(1234.567,2,FALSE)", &cells),
        Variant::Str("1,234.57".into())
    );
    assert_eq!(
        calc("=FIXED(1234.567,0,TRUE)", &cells),
        Variant::Str("1235".into())
    );
    assert_eq!(
        calc("=DOLLAR(-1234.5,2)", &cells),
        Variant::Str("($1,234.50)".into())
    );
    assert_eq!(calc("=BASE(255,16,4)", &cells), Variant::Str("00FF".into()));
    assert_eq!(calc("=DECIMAL(\"FF\",16)", &cells), Variant::Integer(255));
    assert_eq!(calc("=BASE(10,1)", &cells), Variant::Error(ExcelError::Num));
}

#[test]
fn test_tocol_torow() {
    let c = CellMap::new();
    // TOCOL on a literal range of constants (flat sequence)
    assert_eq!(calc("=TOCOL(1)", &c), Variant::Integer(1));
    // with ignore=0 (none): empties pass through
    let mut c2 = CellMap::new();
    c2.insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    c2.insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Empty,
        },
    );
    c2.insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(30),
        },
    );
    // ignore=1 → skip blanks
    assert_eq!(
        calc("=TOCOL(A1:A3, 1)", &c2),
        Variant::Array(vec![Variant::Integer(10), Variant::Integer(30)].into())
    );
    // TOROW same semantics
    assert_eq!(
        calc("=TOROW(A1:A3, 1)", &c2),
        Variant::Array(vec![Variant::Integer(10), Variant::Integer(30)].into())
    );
    let mut matrix = CellMap::new();
    for (row, values) in [(1, [1, 2, 3]), (2, [4, 5, 6])] {
        for (col, value) in values.into_iter().enumerate() {
            matrix.insert(
                (row, col as u32 + 1),
                CellContent {
                    formula: None,
                    value: Variant::Integer(value),
                },
            );
        }
    }
    assert_eq!(
        calc("=TOCOL(A1:C2,0,TRUE)", &matrix),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(4),
                Variant::Integer(2),
                Variant::Integer(5),
                Variant::Integer(3),
                Variant::Integer(6)
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=TOROW(A1:C2,0,TRUE)", &matrix),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(4),
                Variant::Integer(2),
                Variant::Integer(5),
                Variant::Integer(3),
                Variant::Integer(6)
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=TOCOL(VSTACK(SEQUENCE(1,3),SEQUENCE(1,3,4)),0,TRUE)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(4),
                Variant::Integer(2),
                Variant::Integer(5),
                Variant::Integer(3),
                Variant::Integer(6)
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=TOROW(HSTACK(SEQUENCE(2,1),SEQUENCE(2,1,3)),0,TRUE)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(4)
            ]
            .into()
        )
    );
}

#[test]
fn test_wraprows() {
    let c = CellMap::new();
    // SEQUENCE(1,6,1,1) → [1,2,3,4,5,6]
    // WRAPROWS([1,2,3,4,5,6], 3) → [[1,2,3],[4,5,6]] → flat: [1,2,3,4,5,6]
    assert_eq!(
        calc("=WRAPROWS(SEQUENCE(6),3)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(5),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    // WRAPROWS with padding: [1,2,3,4,5] wrap=3 → [[1,2,3],[4,5,0]]
    let mut c2 = CellMap::new();
    for i in 1u32..=5 {
        c2.insert(
            (i, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(i as i64),
            },
        );
    }
    assert_eq!(
        calc("=WRAPROWS(A1:A5, 3, 0)", &c2),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(5),
                Variant::Integer(0),
            ]
            .into()
        )
    );
}

#[test]
fn test_wrapcols() {
    let c = CellMap::new();
    // WRAPCOLS(SEQUENCE(6), 2):
    //   vals=[1,2,3,4,5,6], wrap_count=2, n_cols=3
    //   col0=[1,2], col1=[3,4], col2=[5,6]
    //   row-major 2D (2 rows × 3 cols): [1,3,5, 2,4,6]
    assert_eq!(
        calc("=WRAPCOLS(SEQUENCE(6),2)", &c),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(3),
                Variant::Integer(5),
                Variant::Integer(2),
                Variant::Integer(4),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    // WRAPCOLS([1,2,3,4,5], 2, 0): n_cols=3, last col=[5,0]
    // row-major: [1,3,5, 2,4,0]
    let mut c2 = CellMap::new();
    for i in 1u32..=5 {
        c2.insert(
            (i, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(i as i64),
            },
        );
    }
    assert_eq!(
        calc("=WRAPCOLS(A1:A5, 2, 0)", &c2),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(3),
                Variant::Integer(5),
                Variant::Integer(2),
                Variant::Integer(4),
                Variant::Integer(0),
            ]
            .into()
        )
    );
}

#[test]
fn test_unique_and_sort_two_dimensional_arrays() {
    let mut cells = CellMap::new();
    for (row, values) in [(1, [2, 20]), (2, [1, 10]), (3, [2, 20])] {
        for (col, value) in values.into_iter().enumerate() {
            cells.insert(
                (row, (col + 1) as u32),
                CellContent {
                    formula: None,
                    value: Variant::Integer(value),
                },
            );
        }
    }
    assert_eq!(
        calc("=UNIQUE(A1:B3)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Integer(1),
                Variant::Integer(10),
            ]
            .into()
        )
    );
    // by_col (2nd argument): the two columns differ, so both are kept.
    assert_eq!(
        calc("=UNIQUE(A1:B3,TRUE)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Integer(2),
                Variant::Integer(20),
            ]
            .into()
        )
    );
    // exactly_once (3rd argument): only the row seen once survives.
    assert_eq!(
        calc("=UNIQUE(A1:B3,FALSE,TRUE)", &cells),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(10)].into())
    );
    assert_eq!(
        calc("=UNIQUE(A1:B3,,TRUE)", &cells),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(10)].into())
    );
    // One-dimensional exactly_once.
    assert_eq!(
        calc("=UNIQUE(A1:A3,FALSE,TRUE)", &cells),
        Variant::Integer(1)
    );
    assert_eq!(
        calc("=SORT(A1:B3,1,-1)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Integer(1),
                Variant::Integer(10),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=SORT(A1:B3,1.5,1)", &cells),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=SORT(A1:B3,1,2)", &cells),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=SORT(SEQUENCE(3),1,2)", &cells),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=SORTBY(SEQUENCE(3),SEQUENCE(3),2)", &cells),
        Variant::Error(ExcelError::Value)
    );
    assert_eq!(
        calc("=SORT(A1:B3,1,-1,1)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(20),
                Variant::Integer(2),
                Variant::Integer(10),
                Variant::Integer(1),
                Variant::Integer(20),
                Variant::Integer(2),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=SORTBY(A1:B3,C1:C3,-1)", &{
            let mut sorted_cells = cells.clone();
            for (row, value) in [(1, 5), (2, 9), (3, 7)] {
                sorted_cells.insert(
                    (row, 3),
                    CellContent {
                        formula: None,
                        value: Variant::Integer(value),
                    },
                );
            }
            sorted_cells
        }),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Integer(2),
                Variant::Integer(20),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=SORTBY(A1:B3,C1:C3,-1,D1:D3,1)", &{
            let mut sorted_cells = cells.clone();
            for (row, value) in [(1, 2), (2, 2), (3, 1)] {
                sorted_cells.insert(
                    (row, 3),
                    CellContent {
                        formula: None,
                        value: Variant::Integer(value),
                    },
                );
            }
            for (row, value) in [(1, 30), (2, 10), (3, 20)] {
                sorted_cells.insert(
                    (row, 4),
                    CellContent {
                        formula: None,
                        value: Variant::Integer(value),
                    },
                );
            }
            sorted_cells
        }),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(10),
                Variant::Integer(2),
                Variant::Integer(20),
                Variant::Integer(2),
                Variant::Integer(20),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=SORTBY(A1:B3,C1:C3,2)", &{
            let mut invalid_order_cells = cells.clone();
            for (row, value) in [(1, 5), (2, 9), (3, 7)] {
                invalid_order_cells.insert(
                    (row, 3),
                    CellContent {
                        formula: None,
                        value: Variant::Integer(value),
                    },
                );
            }
            invalid_order_cells
        }),
        Variant::Error(ExcelError::Value)
    );
    let mut filter_cells = cells.clone();
    for (row, value) in [(1, false), (2, true), (3, false)] {
        filter_cells.insert(
            (row, 3),
            CellContent {
                formula: None,
                value: Variant::Boolean(value),
            },
        );
    }
    assert_eq!(
        calc("=FILTER(A1:B3,C1:C3)", &filter_cells),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(10)].into())
    );
    assert_eq!(
        calc("=FILTER(SEQUENCE(2,3),SEQUENCE(1,3))", &cells),
        Variant::Array(
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(4),
                Variant::Integer(5),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=FILTER(SEQUENCE(2,3),SEQUENCE(1,3)>1)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(2),
                Variant::Integer(3),
                Variant::Integer(5),
                Variant::Integer(6),
            ]
            .into()
        )
    );
    assert_eq!(
        calc("=FILTER(SEQUENCE(2,3),SEQUENCE(2,1)>1)", &cells),
        Variant::Array(
            vec![
                Variant::Integer(4),
                Variant::Integer(5),
                Variant::Integer(6)
            ]
            .into()
        )
    );
    assert!(
        evaluate(
            &fparse("=FILTER(SEQUENCE(2,3),SEQUENCE(2,3))").unwrap(),
            &cells
        )
        .is_err()
    );
}

#[test]
fn test_extended_statistical_functions() {
    let cells = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(4)),
        ((4, 1), Variant::Integer(8)),
    ]);
    assert_eq!(calc("=SUMSQ(A1:A4)", &cells), Variant::Integer(85));
    assert!(
        matches!(calc("=GEOMEAN(A1:A4)", &cells), Variant::Float(v) if (v - 2.8284271247461903).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=HARMEAN(A1:A4)", &cells), Variant::Float(v) if (v - 2.1333333333333333).abs() < 1e-12)
    );
    assert_eq!(calc("=DEVSQ(A1:A4)", &cells), Variant::Float(28.75));
    assert_eq!(calc("=AVEDEV(A1:A4)", &cells), Variant::Float(2.25));
    assert_eq!(
        calc("=PERCENTILE.EXC(A1:A4,0.5)", &cells),
        Variant::Integer(3)
    );
    assert_eq!(calc("=QUARTILE.EXC(A1:A4,1)", &cells), Variant::Float(1.25));
    assert_eq!(
        calc("=PERCENTRANK.EXC(A1:A4,4)", &cells),
        Variant::Float(0.6)
    );
    assert!(evaluate(&fparse("=GEOMEAN(A1:A4)").unwrap(), &CellMap::new()).is_err());
}

#[test]
fn test_estimation_and_hypothesis_functions() {
    let cells = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
    ]);
    let two_samples = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((1, 2), Variant::Integer(1)),
        ((2, 2), Variant::Integer(2)),
        ((3, 2), Variant::Integer(4)),
    ]);
    assert!(
        matches!(calc("=FISHER(0.5)", &cells), Variant::Float(v) if (v - 0.5493061443340549).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=FISHERINV(0.5493061443340549)", &cells), Variant::Float(v) if (v - 0.5).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=STANDARDIZE(10,4,3)", &cells), Variant::Float(v) if (v - 2.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=Z.TEST(A1:A3,2)", &cells), Variant::Float(v) if (v - 0.5).abs() < 1e-8)
    );
    assert!(
        matches!(calc("=CONFIDENCE.NORM(0.05,1,100)", &cells), Variant::Float(v) if (v - 0.1959963988186964).abs() < 1e-6)
    );
    let confidence_t = calc("=CONFIDENCE.T(0.05,1,10)", &cells);
    assert!(matches!(confidence_t, Variant::Float(v) if (v - 0.7154368582207706).abs() < 1e-4));
    for test_type in 1..=3 {
        let formula = format!("=TTEST(A1:A3,B1:B3,2,{test_type})");
        assert!(matches!(calc(&formula, &two_samples), Variant::Float(v) if v.is_finite()));
    }
    assert!(matches!(
        calc("=T.TEST(A1:A3,B1:B3,2,2)", &two_samples),
        Variant::Float(v) if v.is_finite()
    ));
    let chi_cells = cells_from(&[
        ((1, 1), Variant::Integer(10)),
        ((2, 1), Variant::Integer(20)),
        ((1, 2), Variant::Integer(20)),
        ((2, 2), Variant::Integer(40)),
        ((1, 3), Variant::Integer(12)),
        ((2, 3), Variant::Integer(18)),
        ((1, 4), Variant::Integer(18)),
        ((2, 4), Variant::Integer(42)),
    ]);
    assert!(matches!(
        calc("=CHITEST(A1:B2,C1:D2)", &chi_cells),
        Variant::Float(value) if (0.0..=1.0).contains(&value)
    ));
    assert!(matches!(
        calc("=CHISQ.TEST(A1:B2,C1:D2)", &chi_cells),
        Variant::Float(value) if (0.0..=1.0).contains(&value)
    ));
    assert_eq!(
        calc("=CHITEST(A1:A3,B1:B2)", &chi_cells),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(calc("=FISHER(1)", &cells), Variant::Error(ExcelError::Num));
    assert_eq!(
        calc("=STANDARDIZE(1,1,0)", &cells),
        Variant::Error(ExcelError::Num)
    );
}

#[test]
fn test_distribution_functions() {
    let cells = CellMap::new();
    assert!(
        matches!(calc("=NORM.S.DIST(0,TRUE)", &cells), Variant::Float(v) if (v - 0.5).abs() < 1e-9)
    );
    assert!(
        matches!(calc("=NORM.S.DIST(0,FALSE)", &cells), Variant::Float(v) if (v - 0.39894228).abs() < 1e-7)
    );
    assert!(matches!(calc("=NORM.S.INV(0.5)", &cells), Variant::Float(v) if v.abs() < 1e-6));
    assert!(matches!(calc("=PHI(0)", &cells), Variant::Float(v) if (v - 0.39894228).abs() < 1e-7));
    assert!(matches!(calc("=GAUSS(0)", &cells), Variant::Float(v) if v.abs() < 1e-9));
    assert!(
        matches!(calc("=BINOM.DIST(2,4,0.5,FALSE)", &cells), Variant::Float(v) if (v - 0.375).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=BINOM.DIST(2,4,0.5,TRUE)", &cells), Variant::Float(v) if (v - 0.6875).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=POISSON.DIST(0,2,FALSE)", &cells), Variant::Float(v) if (v - 0.13533528).abs() < 1e-7)
    );
    assert!(
        matches!(calc("=POISSON.DIST(2,2,TRUE)", &cells), Variant::Float(v) if (v - 0.6766764).abs() < 1e-6)
    );
    assert_eq!(
        calc("=BINOM.DIST(5,4,0.5,FALSE)", &cells),
        Variant::Error(ExcelError::Num)
    );
    assert_eq!(calc("=POISSON.DIST(1,0,TRUE)", &cells), Variant::Float(1.0));
    assert!(
        matches!(calc("=GAMMA.DIST(3,2,3,TRUE)", &cells), Variant::Float(v) if (v - 0.2642411176571153).abs() < 1e-6)
    );
    assert!(
        matches!(calc("=GAMMA.DIST(3,2,3,FALSE)", &cells), Variant::Float(v) if (v - 0.1226264803904808).abs() < 1e-6)
    );
    assert!(
        matches!(calc("=GAMMA.INV(0.2642411176571153,2,3)", &cells), Variant::Float(v) if (v - 3.0).abs() < 1e-5)
    );
    assert!(
        matches!(calc("=CHISQ.DIST.RT(0,2)", &cells), Variant::Float(v) if (v - 1.0).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=F.DIST.RT(0,1,1)", &cells), Variant::Float(v) if (v - 1.0).abs() < 1e-12)
    );
    assert!(matches!(calc("=F.INV(0.5,1,1)", &cells), Variant::Float(v) if (v - 1.0).abs() < 1e-5));
    assert!(
        matches!(calc("=WEIBULL.DIST(1,2,1,TRUE)", &cells), Variant::Float(v) if (v - (1.0 - (-1.0f64).exp())).abs() < 1e-8)
    );
    assert!(
        matches!(calc("=EXPON.DIST(1,1,TRUE)", &cells), Variant::Float(v) if (v - (1.0 - (-1.0f64).exp())).abs() < 1e-8)
    );
    assert!(
        matches!(calc("=LOGNORM.DIST(1,0,1,TRUE)", &cells), Variant::Float(v) if (v - 0.5).abs() < 1e-7)
    );
    assert!(
        matches!(calc("=LOGNORM.INV(0.5,0,1)", &cells), Variant::Float(v) if (v - 1.0).abs() < 1e-7)
    );
    assert!(
        matches!(calc("=BINOM.DIST.RANGE(10,0.5,3,5)", &cells), Variant::Float(v) if (v - (582.0 / 1024.0)).abs() < 1e-12)
    );
    assert_eq!(
        calc("=BINOM.INV(4,0.5,0.6875)", &cells),
        Variant::Integer(2)
    );
    assert_eq!(calc("=BINOM.INV(4,0.5,0)", &cells), Variant::Integer(0));
    assert!(matches!(
        calc("=F.DIST.2T(1,1,1)", &cells),
        Variant::Float(v) if (v - 1.0).abs() < 1e-9
    ));
    assert!(
        matches!(calc("=NEGBINOM.DIST(3,2,0.5,FALSE)", &cells), Variant::Float(v) if (v - 0.125).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=NEGBINOM.DIST(3,2,0.5,TRUE)", &cells), Variant::Float(v) if (v - 0.8125).abs() < 1e-12)
    );
    assert!(
        matches!(calc("=HYPGEOM.DIST(1,4,2,10,FALSE)", &cells), Variant::Float(v) if (v - (16.0 / 30.0)).abs() < 1e-12)
    );
}

#[test]
fn xlookup_and_xmatch_approximate_modes_handle_text_and_search_direction() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("apple".into())),
        ((1, 2), Variant::Integer(1)),
        ((2, 1), Variant::Str("Banana".into())),
        ((2, 2), Variant::Integer(2)),
        ((3, 1), Variant::Str("cherry".into())),
        ((3, 2), Variant::Integer(3)),
        ((1, 3), Variant::Integer(10)),
        ((2, 3), Variant::Integer(20)),
        ((3, 3), Variant::Integer(20)),
    ]);
    let cases: &[(&str, Variant)] = &[
        // Text keys compare case-insensitively against text values.
        (
            "=XLOOKUP(\"blueberry\",A1:A3,B1:B3,\"nf\",-1)",
            Variant::Integer(2),
        ),
        (
            "=XLOOKUP(\"blueberry\",A1:A3,B1:B3,\"nf\",1)",
            Variant::Integer(3),
        ),
        (
            "=XLOOKUP(\"zzz\",A1:A3,B1:B3,\"nf\",1)",
            Variant::Str("nf".into()),
        ),
        (
            "=XLOOKUP(\"BANANA\",A1:A3,B1:B3,\"nf\",-1)",
            Variant::Integer(2),
        ),
        ("=XMATCH(\"blueberry\",A1:A3,-1)", Variant::Integer(2)),
        ("=XMATCH(\"blueberry\",A1:A3,1)", Variant::Integer(3)),
        // Numeric keys skip text values instead of failing.
        ("=XMATCH(15,A1:C3,1)", Variant::Error(ExcelError::Value)),
        ("=XMATCH(15,C1:C3,1)", Variant::Integer(2)),
        ("=XMATCH(15,C1:C3,-1)", Variant::Integer(1)),
        ("=XMATCH(5,C1:C3,-1)", Variant::Error(ExcelError::NA)),
        // search_mode -1 returns the last of several equally close values.
        ("=XMATCH(25,C1:C3,-1,-1)", Variant::Integer(3)),
        ("=XMATCH(25,C1:C3,-1,1)", Variant::Integer(2)),
        ("=XLOOKUP(15,C1:C3,B1:B3,,1,-1)", Variant::Integer(3)),
        ("=XLOOKUP(15,C1:C3,B1:B3,,1)", Variant::Integer(2)),
        ("=XLOOKUP(20,C1:C3,B1:B3,,0,-1)", Variant::Integer(3)),
        // An exact match beats a closer-looking neighbour.
        ("=XLOOKUP(20,C1:C3,B1:B3,,-1)", Variant::Integer(2)),
    ];
    for (formula, expected) in cases {
        assert_eq!(&calc(formula, &c), expected, "{formula}");
    }
}

#[test]
fn exact_lookups_over_ranges_read_in_place() {
    let c = cells_from(&[
        ((1, 1), Variant::Str("a".into())),
        ((1, 2), Variant::Integer(1)),
        ((3, 1), Variant::Str("a".into())),
        ((3, 2), Variant::Integer(3)),
    ]);
    assert_eq!(calc("=MATCH(\"A\",A1:A3,0)", &c), Variant::Integer(1));
    assert_eq!(
        calc("=MATCH(\"z\",A1:A3,0)", &c),
        Variant::Error(ExcelError::NA)
    );
    assert_eq!(calc("=XLOOKUP(\"a\",A1:A3,B1:B3)", &c), Variant::Integer(1));
    // search_mode -1 takes the last hit
    assert_eq!(
        calc("=XLOOKUP(\"a\",A1:A3,B1:B3,0,0,-1)", &c),
        Variant::Integer(3)
    );
}

#[test]
fn sum_with_index_range_endpoint() {
    let mut cells = CellMap::new();
    for row in 1..=10 {
        cells.insert(
            (row, 1),
            CellContent {
                value: Variant::Integer(i64::from(row) + i64::from(row % 2) + 3),
                formula: None,
            },
        );
    }
    assert_eq!(
        calc("=SUM(A1:INDEX(A1:A10,4))", &cells),
        Variant::Integer(24)
    );
    assert_eq!(
        calc("=SUM(A1:INDEX(A1:A10,11))", &cells),
        Variant::Error(ExcelError::Ref)
    );
}

#[test]
fn forecast_ets_extrapolates_a_linear_trend() {
    let mut cells = CellMap::new();
    for row in 1..=10 {
        for (col, value) in [(1, i64::from(row)), (2, i64::from(row) * 10)] {
            cells.insert(
                (row, col),
                CellContent {
                    value: Variant::Integer(value),
                    formula: None,
                },
            );
        }
    }
    approx(calc("=FORECAST.ETS(11,B1:B10,A1:A10)", &cells), 110.0);
    assert_eq!(
        calc("=FORECAST.ETS.SEASONALITY(B1:B10,A1:A10)", &cells),
        Variant::Integer(0)
    );
}

#[test]
fn real_workbook_differences_from_the_1_12_review() {
    let cells = cells_from(&[
        ((1, 1), Variant::Integer(1)),
        ((2, 1), Variant::Integer(2)),
        ((3, 1), Variant::Integer(3)),
        ((1, 2), Variant::Str("one".into())),
        ((1, 3), Variant::Str("two".into())),
        ((1, 4), Variant::Str("three".into())),
    ]);
    // A result vector across, a lookup vector down.
    assert_eq!(
        calc("=LOOKUP(2,A1:A3,B1:D1)", &cells),
        Variant::Str("two".into())
    );
    assert_eq!(
        calc("=DOLLAR(-1,2)", &cells),
        Variant::Str("($1.00)".into())
    );
    assert_eq!(
        calc("=WEEKNUM(45000,-1)", &cells),
        Variant::Error(ExcelError::Num)
    );
    assert_eq!(calc("=VLOOKUP", &cells), Variant::Error(ExcelError::Name));
    assert_eq!(
        calc("=ISBLANK(A1:A3)", &cells),
        Variant::Array(vec![Variant::Boolean(false); 3].into())
    );
    assert_eq!(
        calc("=FIXED(1,2,\"invalid\")", &cells),
        Variant::Error(ExcelError::Value)
    );
    // Whole rows stop at the last used cell.
    assert_eq!(
        calc("=ROWS(INDIRECT(\"1:1\"))", &cells),
        Variant::Integer(1)
    );
    // Past the last column, so a name rather than a cell.
    assert_eq!(
        fparse("=title1").unwrap(),
        FormulaExpr::FuncCall {
            name: "TITLE1".into(),
            args: vec![]
        }
    );
}
