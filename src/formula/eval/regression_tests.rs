//! Fixes found by `sweep_tests`, pinned with hand-checked values.
use super::*;
use crate::formula::parser::parse as fparse;

fn calc(formula: &str) -> Result<Variant, String> {
    evaluate(&fparse(formula)?, &HashMap::new())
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
fn indirect_rejects_text_that_is_not_an_address() {
    assert_eq!(
        calc("=INDIRECT(\"<a><b>1</b></a>\")"),
        Ok(Variant::Error(ExcelError::Ref))
    );
    assert_eq!(
        calc("=INDIRECT(\"$A$1\")"),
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
    assert!(calc("=PERCENTRANK({1,2,3},9)").is_err());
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
