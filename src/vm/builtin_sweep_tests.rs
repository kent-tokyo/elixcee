//! Robustness sweep over the VBA built-in functions and the legacy
//! `WorksheetFunction` members: every known name is called with a spread of
//! wrong, edge-case and ordinary arguments, and nothing may panic.
use super::*;
use crate::parser;

/// Lower-case string literals in `eval_vba_func`'s body that the VM itself
/// reports as known built-ins (`is_known_builtin_function`).
fn builtin_names() -> Vec<String> {
    let source = include_str!("../../crates/elixcee-vba/src/vm/builtins.rs");
    let start = source
        .find("fn eval_vba_func(&mut self")
        .expect("eval_vba_func");
    let body = &source[start..];
    let end = body.find("\n    }\n").expect("end of eval_vba_func");
    let mut names: Vec<String> = body[..end]
        .split('"')
        .skip(1)
        .step_by(2)
        .filter(|text| {
            !text.is_empty()
                && text.len() <= 16
                && text
                    .chars()
                    .all(|c| c.is_ascii_lowercase() || c.is_ascii_digit() || c == '$')
        })
        .map(str::to_string)
        .collect();
    names.sort();
    names.dedup();
    names.retain(|name| is_known_builtin_function(name));
    names
}

const ARGS: &[&str] = &[
    "",
    "1",
    "0",
    "-1",
    "2.5",
    "\"abc\"",
    "\"\"",
    "True",
    "Null",
    "Empty",
    "\"12/31/2024\"",
    "#12/31/2024#",
    "\"12:30:45\"",
    "Array(1, 2, 3)",
    "\"a,b,c\", \",\"",
    "\"abc\", 2",
    "\"abc\", 0",
    "\"abc\", -1",
    "\"abcabc\", \"b\"",
    "\"abcabc\", \"b\", \"X\"",
    "\"abcabc\", \"b\", \"X\", 2, 1",
    "\"abc\", 2, 1",
    "1, 2",
    "1, 2, 3",
    "\"d\", 1, #1/31/2024#",
    "\"m\", 1, #1/31/2024#",
    "\"yyyy\", #1/1/2020#, #3/4/2024#",
    "\"ww\", #1/1/2020#, #3/4/2024#, 2",
    "\"q\", #1/1/2020#, #3/4/2024#",
    "#3/4/2024#, 2",
    "2024, 2, 30",
    "25, 61, 61",
    "1234.5678, \"#,##0.00\"",
    "0.25, \"Percent\"",
    "#3/4/2024 1:02:03 PM#, \"yyyy-mm-dd hh:nn:ss\"",
    "\"Hello\", 1",
    "\"Hello\", 2",
    "\"Hello\", 3",
    "Array(\"a\", \"b\"), \"-\"",
    "1 > 0, \"yes\", \"no\"",
    "False, 1, True, 2",
    "2, \"a\", \"b\", \"c\"",
    "\"1e3\"",
    "\"&H1F\"",
    "255, 3",
    "3, \"x\"",
    "\"abc\", \"ABC\", 1",
    "\"abc\", \"ABC\", 0",
    "1E+300",
];

fn run(source: &str) -> Result<(), String> {
    let program = parser::parse(source)?;
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.run_sub(&program, "T")
}

#[test]
fn every_vba_builtin_survives_an_argument_sweep() {
    let names = builtin_names();
    assert!(
        names.len() > 80,
        "found only {} built-ins: {names:?}",
        names.len()
    );
    for name in &names {
        for args in ARGS {
            let source = format!("Sub T()\n    x = {name}({args})\nEnd Sub\n");
            let outcome = std::panic::catch_unwind(|| run(&source));
            assert!(outcome.is_ok(), "{name}({args}) panicked");
        }
    }
}

#[test]
fn every_legacy_worksheet_function_survives_an_argument_sweep() {
    const RANGE_ARGS: &[&str] = &[
        "",
        "Range(\"A1:A5\")",
        "Range(\"A1:A5\"), 2",
        "Range(\"A1:A5\"), \">2\"",
        "Range(\"A1:A5\"), \">2\", Range(\"B1:B5\")",
        "3, Range(\"A1:A5\"), 0",
        "3, Range(\"A1:A5\"), 1",
        "\"-\", True, Range(\"A1:A5\")",
        "Range(\"A1:A5\"), 9",
        "2.5, 1",
        "-4",
        "8, 2",
        "\"x\"",
    ];
    for name in LEGACY_WSF {
        for args in RANGE_ARGS {
            for prefix in ["WorksheetFunction", "Application"] {
                let source = format!(
                    "Sub T()\n    For i = 1 To 5\n        Cells(i, 1).Value = i\n        Cells(i, 2).Value = i * 2\n    Next i\n    x = {prefix}.{name}({args})\nEnd Sub\n"
                );
                let outcome = std::panic::catch_unwind(|| run(&source));
                assert!(outcome.is_ok(), "{prefix}.{name}({args}) panicked");
            }
        }
    }
}

/// Formula-engine function names from `eval_func`'s dispatch table.
fn formula_function_names() -> Vec<String> {
    let source = include_str!("../formula/eval.rs");
    let start = source.find("\nfn eval_func(").expect("eval_func");
    let body = &source[start..];
    let end = body.find("\n}\n").expect("end of eval_func");
    let mut names = Vec::new();
    for line in body[..end].lines() {
        let line = line.trim_start();
        if !line.starts_with('"') || !line.contains("=>") {
            continue;
        }
        for part in line.split("=>").next().unwrap().split('|') {
            let name = part.trim().trim_matches('"');
            if !name.is_empty() {
                names.push(name.to_string());
            }
        }
    }
    names.sort();
    names.dedup();
    names
}

/// Writing a dynamic-array formula into a worksheet cell sizes its spill
/// (`formula_spill_shape`) per function; every function goes through that
/// path with array-shaped and scalar arguments.
#[test]
fn every_formula_function_spills_safely_from_a_worksheet_cell() {
    const SHAPES: &[&str] = &[
        "A1:B4",
        "A1:A4",
        "A1:B4,1",
        "A1:B4,2,1",
        "A1:A4,B1:B4",
        "A1:B4,1,1,TRUE",
        "A1:B4,-1,2",
        "{1,2;3,4}",
        "{1,2;3,4},2",
        "{1,2;3,4},{TRUE;FALSE}",
        "3",
        "2,3",
        "2,3,10,2",
        "\"a,b;c\",\",\",\";\"",
        "A1:A4,LAMBDA(x,x*2)",
        "A1:B4,LAMBDA(r,SUM(r))",
        "C1:C4,A1:A4,LAMBDA(x,SUM(x))",
        "C1:C4,C1:C4,A1:A4,LAMBDA(x,SUM(x))",
        "A1:B4,3,,0",
    ];
    for name in formula_function_names() {
        for args in SHAPES {
            let outcome = std::panic::catch_unwind(|| {
                let mut vm = Vm::new();
                for row in 1..=4u32 {
                    vm.set_cell_value(row, 1, Variant::Integer(row as i64))
                        .unwrap();
                    vm.set_cell_value(row, 2, Variant::Integer(10 - row as i64))
                        .unwrap();
                    vm.set_cell_value(
                        row,
                        3,
                        Variant::Str(["a", "b", "a", "c"][row as usize - 1].into()),
                    )
                    .unwrap();
                }
                let _ = vm.set_cell_formula(6, 6, &format!("={name}({args})"));
            });
            assert!(outcome.is_ok(), "={name}({args}) panicked in a cell");
        }
    }
}
