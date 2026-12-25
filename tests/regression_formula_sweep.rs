//! Regression, forecasting and test statistics with every mix of good and
//! bad argument shapes: each call must finish without panicking.

use elixcee::vm::{Variant, Vm};

const FUNCTIONS: &[(&str, usize)] = &[
    ("LINEST", 4),
    ("LOGEST", 4),
    ("TREND", 4),
    ("GROWTH", 4),
    ("FORECAST.ETS", 6),
    ("FORECAST.ETS.SEASONALITY", 4),
    ("FORECAST.ETS.CONFINT", 7),
    ("FORECAST.ETS.STAT", 6),
    ("T.TEST", 4),
    ("Z.TEST", 3),
    ("F.TEST", 2),
    ("CHITEST", 2),
    ("FORECAST", 3),
    ("STEYX", 2),
    ("PERCENTRANK", 3),
    ("TRIMMEAN", 2),
    ("BINOM.DIST.RANGE", 4),
    ("BETA.DIST", 6),
    ("BETA.INV", 5),
];

/// Ranges set up below, and scalars that are out of range for most arguments.
const ARGS: &[&str] = &[
    "A1:A8", "B1:B8", "C1:C8", "D1:D8", "A1:B8", "E1:E8", "A1:A3", "A1:D1", "Z1:Z4", "0", "1", "2",
    "-1", "0.5", "100", "1E+308", "TRUE", "\"x\"", "#N/A", "{1,2,3}",
];

#[test]
fn regression_functions_never_panic() {
    let mut vm = Vm::new();
    for row in 1..=8i64 {
        let values = [
            Variant::Integer(row),
            Variant::Float((row * row) as f64 + 0.25),
            Variant::Integer(5),
            Variant::Integer(if row % 2 == 0 { -row } else { 0 }),
            if row % 3 == 0 {
                Variant::Str("t".into())
            } else {
                Variant::Integer(row % 4)
            },
        ];
        for (col, value) in values.into_iter().enumerate() {
            vm.set_cell_value(row as u32, col as u32 + 1, value)
                .unwrap();
        }
    }
    for &(name, max) in FUNCTIONS {
        for count in 1..=max {
            // Every argument in every position, over three backgrounds.
            for base in ["A1:A8", "B1:B8", "1"] {
                for position in 0..count {
                    for arg in ARGS {
                        let mut args = vec![base; count];
                        args[position] = arg;
                        let formula = format!("={name}({})", args.join(","));
                        let _ = vm.set_cell_formula(20, 8, &formula);
                        let _ = vm.recalculate_all();
                    }
                }
            }
        }
    }
}

/// Every function the evaluator dispatches, with array-valued arguments in
/// each position, spilled into the sheet.
#[test]
fn every_function_with_array_arguments() {
    let source = include_str!("../src/formula/eval.rs");
    let names: std::collections::BTreeSet<&str> = source
        .split('"')
        .skip(1)
        .step_by(2)
        .filter(|s| {
            (2..30).contains(&s.len())
                && s.bytes()
                    .all(|b| b.is_ascii_uppercase() || b.is_ascii_digit() || b == b'.')
                && s.starts_with(|c: char| c.is_ascii_uppercase())
        })
        .collect();
    assert!(names.len() > 300);
    let mut vm = Vm::new();
    for row in 1..=4i64 {
        for col in 1..=3i64 {
            let value = match (row, col) {
                (4, 1) => Variant::Str("z".into()),
                (4, 2) => Variant::Boolean(true),
                (4, 3) => Variant::Empty,
                _ => Variant::Integer(row * col - 3),
            };
            vm.set_cell_value(row as u32, col as u32, value).unwrap();
        }
    }
    let arrays = [
        "A1:C4",
        "A1:A4",
        "A1:C1",
        "{1,2;3,4}",
        "A1:C4*2",
        "-A1:A4",
        "A1:A4>0",
        "Z1:Z3",
        "2",
        "-1",
        "0",
        "\"a\"",
        "1/0",
        "",
    ];
    for name in &names {
        for count in 0..=4 {
            for base in ["A1:A4", "2", "{0.5,0.25}"] {
                for position in 0..count.max(1) {
                    for arg in arrays {
                        let mut args = vec![base; count];
                        if count > 0 {
                            args[position] = arg;
                        }
                        let formula = format!("={name}({})", args.join(","));
                        let _ = vm.set_cell_formula(1, 10, &formula);
                        let _ = vm.recalculate_all_with_spills();
                        if count == 0 {
                            break;
                        }
                    }
                }
            }
        }
    }
}
