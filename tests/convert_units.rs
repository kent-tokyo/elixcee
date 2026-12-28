//! Every unit `CONVERT` knows, through the public workbook calculator.

use std::collections::HashMap;

use elixcee::formula::calculate_workbook;
use elixcee::types::{CellContent, Variant};

// Left out: "oz" is Excel's fluid ounce, "h" is not an Excel unit, and the
// temperature scales have their own tests.
const UNITS: &[(&str, &[&str])] = &[
    (
        "length",
        &[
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
        ],
    ),
    (
        "mass",
        &[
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
            "ounce",
            "ounces",
            "stone",
            "st",
            "ton",
            "tonne",
            "tonnes",
            "u",
            "amu",
        ],
    ),
    (
        "time",
        &[
            "s", "sec", "second", "seconds", "min", "minute", "minutes", "hr", "hour", "hours",
            "d", "day", "days", "week", "weeks",
        ],
    ),
    (
        "area",
        &[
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
        ],
    ),
    (
        "volume",
        &[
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
        ],
    ),
    (
        "force",
        &[
            "n",
            "force_n",
            "newton",
            "newtons",
            "dyn",
            "dyne",
            "dynes",
            "lbf",
            "poundforce",
        ],
    ),
    (
        "pressure",
        &[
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
        ],
    ),
    (
        "energy",
        &[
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
        ],
    ),
    ("frequency", &["hz", "hertz", "khz", "mhz", "ghz"]),
    (
        "information",
        &["bit", "bits", "byte", "bytes", "kbit", "kbyte"],
    ),
    ("power", &["w", "watt", "watts", "kw", "mw", "horsepower"]),
    (
        "speed",
        &["m/s", "mps", "km/h", "kph", "mph", "knot", "knots"],
    ),
];

fn evaluate(formulas: &[String]) -> Vec<Variant> {
    let mut sheet = elixcee::CellMap::default();
    for (row, formula) in formulas.iter().enumerate() {
        sheet.insert(
            (row as u32 + 1, 1),
            CellContent {
                formula: Some(formula.clone()),
                value: Variant::Empty,
            },
        );
    }
    let mut book = HashMap::from([("sheet1".to_string(), sheet)]);
    calculate_workbook(&mut book, &HashMap::new()).unwrap();
    let sheet = &book["sheet1"];
    (1..=formulas.len() as u32)
        .map(|row| sheet.get(&(row, 1)).unwrap().value.clone())
        .collect()
}

fn number(value: &Variant) -> f64 {
    match value {
        Variant::Integer(n) => *n as f64,
        Variant::Float(f) => *f,
        other => panic!("expected a number, got {other:?}"),
    }
}

#[test]
fn every_unit_round_trips_through_its_category() {
    for (category, units) in UNITS {
        let base = units[0];
        let formulas: Vec<String> = units
            .iter()
            .map(|unit| format!("=CONVERT(CONVERT(8,\"{unit}\",\"{base}\"),\"{base}\",\"{unit}\")"))
            .collect();
        for (unit, value) in units.iter().zip(evaluate(&formulas)) {
            assert!(
                !matches!(value, Variant::Error(_)),
                "{category}: {unit} is {value:?}"
            );
            let got = number(&value);
            assert!((got - 8.0).abs() < 1e-6, "{category}: {unit} gave {got}");
        }
    }
}

#[test]
fn known_conversions_and_mismatched_categories() {
    let cases = [
        ("=CONVERT(1,\"in\",\"cm\")", 2.54),
        ("=CONVERT(1,\"ft\",\"in\")", 12.0),
        ("=CONVERT(1,\"kbyte\",\"bit\")", 8000.0),
        ("=CONVERT(1,\"kwh\",\"wh\")", 1000.0),
        ("=CONVERT(1,\"kcal\",\"cal\")", 1000.0),
        ("=CONVERT(1,\"day\",\"hr\")", 24.0),
        ("=CONVERT(100,\"C\",\"F\")", 212.0),
        ("=CONVERT(32,\"fah\",\"cel\")", 0.0),
        ("=CONVERT(0,\"C\",\"K\")", 273.15),
    ];
    let formulas: Vec<String> = cases.iter().map(|c| c.0.to_string()).collect();
    for ((formula, want), value) in cases.iter().zip(evaluate(&formulas)) {
        assert!((number(&value) - want).abs() < 1e-9, "{formula}");
    }
    let bad = evaluate(&[
        "=CONVERT(1,\"m\",\"g\")".to_string(),
        "=CONVERT(1,\"parsec?\",\"m\")".to_string(),
    ]);
    for value in bad {
        assert!(matches!(value, Variant::Error(_)), "{value:?}");
    }
}
