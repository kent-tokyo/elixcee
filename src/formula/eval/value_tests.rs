//! Hand-checked results for functions whose branches the older tests
//! didn't reach. Expected values are textbook results, not engine output.
use super::*;
use crate::formula::parser::parse as fparse;

/// A1:A5 = 1..5, B1:B5 = 2,4,6,8,10, C1:C5 = "x", TRUE, empty, #DIV/0!, 2.5,
/// D1:D5 = a, b, a, b, a.
fn sheet() -> HashMap<(u32, u32), CellContent> {
    let mut cells = HashMap::new();
    let mut put = |r: u32, c: u32, value: Variant| {
        cells.insert(
            (r, c),
            CellContent {
                formula: None,
                value,
            },
        );
    };
    for r in 1..=5u32 {
        put(r, 1, Variant::Integer(r as i64));
        put(r, 2, Variant::Integer(2 * r as i64));
    }
    put(1, 3, Variant::Str("x".into()));
    put(2, 3, Variant::Boolean(true));
    put(4, 3, Variant::Error(ExcelError::DivZero));
    put(5, 3, Variant::Float(2.5));
    for (r, g) in [(1, "a"), (2, "b"), (3, "a"), (4, "b"), (5, "a")] {
        put(r, 4, Variant::Str(g.into()));
    }
    cells
}

fn calc(formula: &str) -> Result<Variant, String> {
    evaluate(&fparse(formula)?, &sheet())
}

fn num(formula: &str) -> f64 {
    match calc(formula) {
        Ok(Variant::Integer(i)) => i as f64,
        Ok(Variant::Float(f)) => f,
        other => panic!("{formula}: {other:?}"),
    }
}

fn close(formula: &str, expected: f64) {
    let value = num(formula);
    assert!(
        (value - expected).abs() <= 1e-9 * expected.abs().max(1.0),
        "{formula}: {value} != {expected}"
    );
}

fn error(formula: &str, expected: ExcelError) {
    assert_eq!(calc(formula), Ok(Variant::Error(expected)), "{formula}");
}

fn fails(formula: &str) {
    let result = calc(formula);
    assert!(
        matches!(result, Err(_) | Ok(Variant::Error(_))),
        "{formula} should fail: {result:?}"
    );
}

#[test]
fn convert_knows_every_unit_and_converts_between_them() {
    for unit in [
        "m",
        "meter",
        "meters",
        "km",
        "kilometer",
        "kilometers",
        "cm",
        "centimeter",
        "centimeters",
        "mm",
        "millimeter",
        "millimeters",
        "um",
        "micron",
        "microns",
        "in",
        "inch",
        "inches",
        "ft",
        "foot",
        "feet",
        "yd",
        "yard",
        "yards",
        "mi",
        "mile",
        "miles",
        "nmi",
        "nauticalmile",
        "nauticalmiles",
        "ang",
        "angstrom",
        "angstroms",
        "pica",
        "picas",
        "g",
        "gram",
        "grams",
        "kg",
        "kilogram",
        "kilograms",
        "mg",
        "milligram",
        "milligrams",
        "lbm",
        "lb",
        "pound",
        "pounds",
        "ozm",
        "oz",
        "ounce",
        "ounces",
        "stone",
        "st",
        "ton",
        "tonne",
        "tonnes",
        "sg",
        "slug",
        "slugs",
        "u",
        "amu",
        "s",
        "sec",
        "second",
        "seconds",
        "min",
        "minute",
        "minutes",
        "h",
        "hr",
        "hour",
        "hours",
        "d",
        "day",
        "days",
        "week",
        "weeks",
        "m2",
        "squaremeter",
        "squaremeters",
        "km2",
        "squarekilometer",
        "squarekilometers",
        "cm2",
        "squarecentimeter",
        "squarecentimeters",
        "ft2",
        "squarefoot",
        "squarefeet",
        "in2",
        "squareinch",
        "squareinches",
        "acre",
        "acres",
        "ha",
        "hectare",
        "hectares",
        "l",
        "liter",
        "liters",
        "litre",
        "litres",
        "ml",
        "milliliter",
        "milliliters",
        "millilitre",
        "millilitres",
        "m3",
        "cubicmeter",
        "cubicmeters",
        "cm3",
        "cubiccentimeter",
        "cubiccentimeters",
        "gal",
        "gallon",
        "gallons",
        "qt",
        "quart",
        "quarts",
        "pt",
        "pint",
        "pints",
        "cup",
        "cups",
        "tsp",
        "teaspoon",
        "teaspoons",
        "tbsp",
        "tbs",
        "tablespoon",
        "tablespoons",
        "in3",
        "cubicinch",
        "cubicinches",
        "ft3",
        "cubicfoot",
        "cubicfeet",
        "yd3",
        "cubicyard",
        "cubicyards",
        "n",
        "force_n",
        "newton",
        "newtons",
        "dyn",
        "dyne",
        "dynes",
        "lbf",
        "poundforce",
        "pa",
        "pascal",
        "pascals",
        "kpa",
        "bar",
        "atm",
        "atmosphere",
        "atmospheres",
        "psi",
        "mmhg",
        "torr",
        "j",
        "joule",
        "joules",
        "kj",
        "cal",
        "calorie",
        "calories",
        "kcal",
        "wh",
        "kwh",
        "btu",
        "ev",
        "electronvolt",
        "electronvolts",
        "hz",
        "hertz",
        "khz",
        "mhz",
        "ghz",
        "bit",
        "bits",
        "byte",
        "bytes",
        "kbit",
        "kbyte",
        "w",
        "watt",
        "watts",
        "kw",
        "mw",
        "hp",
        "horsepower",
        "m/s",
        "mps",
        "km/h",
        "kph",
        "mph",
        "knot",
        "knots",
        "c",
        "celsius",
        "f",
        "fahrenheit",
        "k",
        "kelvin",
    ] {
        close(&format!("=CONVERT(1,\"{unit}\",\"{unit}\")"), 1.0);
    }
    close("=CONVERT(1,\"in\",\"cm\")", 2.54);
    close("=CONVERT(1,\"mi\",\"km\")", 1.609344);
    close("=CONVERT(100,\"C\",\"F\")", 212.0);
    close("=CONVERT(32,\"F\",\"K\")", 273.15);
    close("=CONVERT(1,\"lbm\",\"kg\")", 0.45359237);
    close("=CONVERT(1,\"hr\",\"min\")", 60.0);
    close("=CONVERT(1,\"gal\",\"l\")", 3.785411784);
    close("=CONVERT(1,\"atm\",\"pa\")", 101325.0);
    close("=CONVERT(1,\"kwh\",\"j\")", 3.6e6);
    close("=CONVERT(1,\"ft2\",\"in2\")", 144.0);
    close("=CONVERT(1,\"byte\",\"bit\")", 8.0);
    error("=CONVERT(1,\"m\",\"kg\")", ExcelError::Num);
    error("=CONVERT(1,\"zz\",\"m\")", ExcelError::NA);
    error("=CONVERT(1,\"m\",\"zz\")", ExcelError::NA);
    fails("=CONVERT(1,\"m\")");
}

#[test]
fn aggregate_covers_every_function_number() {
    // 1..5: mean 3, sample sd sqrt(2.5), population sd sqrt(2).
    close("=AGGREGATE(1,0,A1:A5)", 3.0);
    close("=AGGREGATE(2,0,A1:A5)", 5.0);
    close("=AGGREGATE(4,0,A1:A5)", 5.0);
    close("=AGGREGATE(5,0,A1:A5)", 1.0);
    close("=AGGREGATE(6,0,A1:A5)", 120.0);
    close("=AGGREGATE(7,0,A1:A5)", 2.5f64.sqrt());
    close("=AGGREGATE(8,0,A1:A5)", 2f64.sqrt());
    close("=AGGREGATE(9,0,A1:A5)", 15.0);
    close("=AGGREGATE(10,0,A1:A5)", 2.5);
    close("=AGGREGATE(11,0,A1:A5)", 2.0);
    close("=AGGREGATE(12,0,A1:A4)", 2.5);
    close("=AGGREGATE(12,0,A1:A5)", 3.0);
    // no value repeats: no mode, as MODE.SNGL
    error("=AGGREGATE(13,0,A1:A5)", ExcelError::NA);
    close("=AGGREGATE(13,0,A1:A5,A2)", 2.0);
    close("=AGGREGATE(14,0,A1:A5,2)", 4.0);
    close("=AGGREGATE(15,0,A1:A5,2)", 2.0);
    close("=AGGREGATE(16,0,A1:A5,0.5)", 3.0);
    close("=AGGREGATE(17,0,A1:A5,1)", 2.0);
    close("=AGGREGATE(18,0,A1:A5,0.5)", 3.0);
    close("=AGGREGATE(19,0,A1:A5,2)", 3.0);
    // Option 6 skips the #DIV/0! in C4; option 0 returns it.
    close("=AGGREGATE(9,6,C1:C5)", 2.5);
    close("=AGGREGATE(1,6,A1:A5,A1:A5)", 3.0);
    error("=AGGREGATE(9,0,C1:C5)", ExcelError::DivZero);
    error("=AGGREGATE(3,0,A1:C5)", ExcelError::DivZero);
    error("=AGGREGATE(1,\"x\",A1)", ExcelError::Value);
    for formula in [
        "=AGGREGATE(1,6,C3)",
        "=AGGREGATE(4,6,C3)",
        "=AGGREGATE(5,6,C3)",
        "=AGGREGATE(7,6,C5)",
        "=AGGREGATE(8,6,C3)",
        "=AGGREGATE(12,6,C3)",
        "=AGGREGATE(13,6,C3)",
        "=AGGREGATE(14,0,A1:A5,9)",
        "=AGGREGATE(14,0,A1:A5)",
        "=AGGREGATE(16,0,A1:A5)",
        "=AGGREGATE(1,0)",
    ] {
        fails(formula);
    }
}

#[test]
fn asc_halves_ascii_spaces_and_plain_katakana() {
    assert_eq!(
        calc(
            "=ASC(\"アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン\")"
        ),
        Ok(Variant::Str(
            "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝ".into()
        ))
    );
    // Voiced kana become a half-width kana plus a half-width voicing mark.
    assert_eq!(
        calc("=ASC(\"ＡＢＣ　１２３ガ\")"),
        Ok(Variant::Str("ABC 123ｶﾞ".into()))
    );
    fails("=ASC(\"a\",\"b\")");
}

#[test]
fn datedif_units_match_excel() {
    let span = "DATE(2020,1,15),DATE(2023,3,10)";
    close(&format!("=DATEDIF({span},\"Y\")"), 3.0);
    close(&format!("=DATEDIF({span},\"M\")"), 37.0);
    close(&format!("=DATEDIF({span},\"D\")"), 1150.0);
    close(&format!("=DATEDIF({span},\"YM\")"), 1.0);
    close(&format!("=DATEDIF({span},\"YD\")"), 54.0);
    // MD counts from the start day in the month before the end date.
    close(&format!("=DATEDIF({span},\"MD\")"), 23.0);
    close("=DATEDIF(DATE(2020,3,31),DATE(2020,4,1),\"MD\")", 1.0);
    close("=DATEDIF(DATE(2019,12,20),DATE(2020,1,5),\"md\")", 16.0);
    close("=DATEDIF(DATE(2015,1,31),DATE(2015,3,1),\"MD\")", -2.0);
    fails("=DATEDIF(DATE(2023,1,1),DATE(2020,1,1),\"Y\")");
    fails("=DATEDIF(DATE(2020,1,1),DATE(2023,1,1),\"Q\")");
    fails("=DATEDIF(1,2)");
}

#[test]
fn regression_arrays_have_the_textbook_shape() {
    // y = 2x exactly: slope 2, intercept 0, r2 1, df 3.
    assert_eq!(
        calc("=LINEST(B1:B5)"),
        Ok(Variant::Array(vec![
            Variant::Integer(2),
            Variant::Integer(0)
        ]))
    );
    let Ok(Variant::Array(stats)) = calc("=LINEST(B1:B5,A1:A5,TRUE,TRUE)") else {
        panic!()
    };
    assert_eq!(stats.len(), 10);
    assert_eq!(stats[4], Variant::Integer(1));
    assert_eq!(stats[7], Variant::Integer(3));
    // ln y = ln 2 + ln x isn't linear in x, so LOGEST gives a best fit m>1.
    let Ok(Variant::Array(fit)) = calc("=LOGEST(B1:B5,A1:A5)") else {
        panic!()
    };
    assert!(matches!(fit[0], Variant::Float(m) if m > 1.0));
    let Ok(Variant::Array(fit)) = calc("=LOGEST(B1:B5,A1:A5,FALSE)") else {
        panic!()
    };
    assert_eq!(fit[1], Variant::Float(1.0));
    let Ok(Variant::Array(stats)) = calc("=LOGEST(B1:B5,A1:A5,TRUE,TRUE)") else {
        panic!()
    };
    assert_eq!(stats.len(), 10);
    fails("=LOGEST(B1:B5,A1:B5)");
    fails("=LOGEST({1,-2,3})");
    fails("=LINEST({1,2,3},{1,2})");
}

#[test]
fn pivotby_and_groupby_reject_malformed_arguments() {
    for formula in [
        "=PIVOTBY(D1:D5,D1:D5,A1:A5)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A4,SUM)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,7)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0.5)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,HSTACK())",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,1)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,5)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,2)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,0,0,-2)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,0,0,0,0,{TRUE,FALSE})",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,0,0,0,0,,9)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,0,0,0,0,,0.5)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,0,9)",
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,0,0,0)",
        "=GROUPBY(D1:D5,A1:A5)",
        "=GROUPBY(D1:D5,A1:A4,SUM)",
        "=GROUPBY(D1:D5,A1:A5,SUM,7)",
        "=GROUPBY(D1:D5,A1:A5,SUM,0.5)",
        "=GROUPBY(D1:D5,A1:A5,1)",
        "=GROUPBY(D1:D5,A1:A5,SUM,0,5)",
        "=GROUPBY(D1:D5,A1:A5,SUM,0,0,9)",
        "=GROUPBY(D1:D5,A1:A5,SUM,0,0,0,{TRUE,FALSE})",
    ] {
        fails(formula);
    }
}

#[test]
fn pivotby_and_groupby_aggregate_by_group() {
    // a: 1+3+5 = 9, b: 2+4 = 6.
    let Ok(Variant::Array(values)) = calc("=GROUPBY(D1:D5,A1:A5,SUM)") else {
        panic!()
    };
    assert!(values.contains(&Variant::Integer(9)), "{values:?}");
    assert!(values.contains(&Variant::Integer(6)), "{values:?}");
    let Ok(Variant::Array(values)) = calc("=GROUPBY(D1:D5,A1:A5,SUM,0,1)") else {
        panic!()
    };
    assert!(
        values.contains(&Variant::Integer(15)),
        "grand total: {values:?}"
    );
    let Ok(Variant::Array(values)) = calc("=PIVOTBY(D1:D5,D1:D5,A1:A5,SUM,0,1,1,1,1)") else {
        panic!()
    };
    assert!(values.contains(&Variant::Integer(9)), "{values:?}");
    assert!(values.contains(&Variant::Integer(15)), "{values:?}");
    let Ok(Variant::Array(values)) = calc(
        "=PIVOTBY(D1:D5,D1:D5,A1:A5,HSTACK(SUM,COUNT),0,-1,-1,-1,-1,{TRUE;TRUE;FALSE;TRUE;TRUE},1)",
    ) else {
        panic!()
    };
    // Row 3 (a = 3) is filtered out: a sums to 6 over 2 rows, b to 6, total 12.
    assert_eq!(
        &values[..7],
        &[
            Variant::Empty,
            Variant::Integer(6),
            Variant::Integer(2),
            Variant::Integer(6),
            Variant::Integer(2),
            Variant::Integer(12),
            Variant::Integer(4),
        ]
    );
}
