//! Robustness sweep: every function name in `eval_func`'s dispatch table is
//! called with a spread of wrong, edge-case and ordinary arguments. Nothing
//! may panic, and a call with far too many arguments must be rejected.
use super::*;
use crate::formula::parser::parse as fparse;

/// Function names from `eval_func`'s match arms, read from this module's own
/// source so the sweep follows the dispatch table as it grows.
fn dispatch_names() -> Vec<String> {
    let source = include_str!("../eval.rs");
    let start = source.find("\nfn eval_func(").expect("eval_func");
    let body = &source[start..];
    let end = body.find("\n}\n").expect("end of eval_func");
    let mut names = Vec::new();
    for line in body[..end].lines() {
        let line = line.trim_start();
        if !line.starts_with('"') || !line.contains("=>") {
            continue;
        }
        let head = line.split("=>").next().unwrap();
        for part in head.split('|') {
            let name = part.trim().trim_matches('"');
            if !name.is_empty()
                && name
                    .chars()
                    .all(|c| c.is_ascii_uppercase() || c.is_ascii_digit() || c == '.' || c == '_')
            {
                names.push(name.to_string());
            }
        }
    }
    names.sort();
    names.dedup();
    names
}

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
        put(r, 2, Variant::Float(r as f64 * 1.5));
    }
    put(1, 3, Variant::Str("x".into()));
    put(2, 3, Variant::Boolean(true));
    put(4, 3, Variant::Error(ExcelError::DivZero));
    put(5, 3, Variant::Str("2024-01-02".into()));
    cells
}

const ARGS: &[&str] = &[
    "",
    "1",
    "0",
    "-1",
    "0.5",
    "\"x\"",
    "\"\"",
    "TRUE",
    "#N/A",
    "A1:A5",
    "A1:B5",
    "C1:C5",
    "{1,2;3,4}",
    "1,2",
    "-1,-1",
    "\"x\",\"y\"",
    "A1:A5,B1:B5",
    "A1:A5,2",
    "2,A1:A5",
    "1,0",
    "0.5,2",
    "\"x\",1",
    "A1:A5,\">2\"",
    "#N/A,1",
    "1,2,3",
    "A1:A5,B1:B5,1",
    "A1:A5,1,2",
    "1,2,0",
    "0.1,2,3",
    "\"a\",\"b\",\"c\"",
    "1,2,3,4",
    "A1:A5,B1:B5,A1:A5,B1:B5",
    "0.1,1,2,3,0",
    "1,2,3,4,5,6",
    "A1:A5,1,A1:A5,2,A1:A5,3",
    "45000",
    "45000,45100",
    "45000,45100,1",
    "45000,45100,\"x\"",
    "45000,45100,3,0.05,100,2",
    "\"2024-01-02\"",
    "\"3+4i\"",
    "\"3+4i\",\"1-2i\"",
    "\"3+4j\",2",
    "\"1010\"",
    "\"1010\",2",
    "\"FF\",4",
    "\"a,b;c\",\",\"",
    "\"a,b;c\",\",\",\";\"",
    "\"<a><b>1</b></a>\",\"//b\"",
    "\"abc\",\"[a-z]\"",
    "\"abc\",\"(\",1",
    "{1,2,3,4,5}",
    "{1,2,3,4,5},{2,4,6,8,10}",
    "{1,2,3,4,5},{2,4,6,8,10},TRUE,TRUE",
    "{-1,2,-3,4,5},{2,4,6,8,10},2,1",
    "{1,2;3,4},{5,6;7,8}",
    "{1,2;3,4},2,1",
    "{\"b\";\"a\";\"c\"}",
    "{\"b\";\"a\";\"c\"},1,-1",
    "{1;2;3},{\"a\";\"b\";\"a\"},{4;5;6}",
    "{1;2;3},{\"a\";\"b\";\"a\"},{4;5;6},\"x\"",
    "D1:D5,A1:A5,LAMBDA(x,SUM(x))",
    "A1:A5,LAMBDA(x,x*2)",
    "A1:A5,0,LAMBDA(a,b,a+b)",
    "3,2,LAMBDA(r,c,r*c)",
    "A1:A5,\"<>3\"",
    "A1:A5,\"<=2\",B1:B5",
    "B1:B5,A1:A5,\">1\",A1:A5,\"<5\"",
    "C1:C5,\"x*\"",
    "C1:C5,\"?\",A1:A5",
    "0.05,10,1000",
    "0.05,10,1000,0,1",
    "0.05,10,-1000,0,0,0.1",
    "0.05,1,10,1000",
    "0.05,1,10,1000,0,1",
    "1000,100,5,1",
    "1000,100,5,1,1.5",
    "1000,100,5,0,1,1.5,TRUE",
    "45000,45400,0.05,100,2,1",
    "45000,45400,0.05,0.06,100,2,1",
    "45000,45400,98,0.05,100,2,1",
    "0.5,2,3,TRUE",
    "0.5,2,3,FALSE",
    "2,3,0,1,TRUE",
    "0.5,2,3,0,1",
    "-0.5,2",
    "1.5,-2,0.5",
    "100,1",
    "\"x\",#N/A,TRUE",
    "#DIV/0!,#N/A",
    "A1:A5,{1,2}",
    "{TRUE,FALSE,TRUE}",
    "1,\"x\",2,\"y\",3",
    "1,1,\"x\",2,\"y\",\"z\"",
    "TRUE,1,FALSE,2",
];

/// Functions that take no arguments, or a reference that defaults sensibly,
/// so `F()` is not an error.
const ZERO_ARG_OK: &[&str] = &[
    "COLUMN",
    "FALSE",
    "NA",
    "NOW",
    "PI",
    "RAND",
    "ROW",
    "SHEET",
    "SHEETS",
    "TODAY",
    "TRUE",
    "INFO",
    "CELL",
    "RANDARRAY",
];

/// Functions that accept 300 arguments: variadic ones, plus a few that
/// ignore extra trailing arguments.
const VARIADIC_OK: &[&str] = &[
    "ADDRESS",
    "AGGREGATE",
    "AND",
    "AVEDEV",
    "AVERAGE",
    "AVERAGEA",
    "CEILING",
    "CEILING.MATH",
    "CHOOSE",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "COLUMN",
    "CONCAT",
    "CONCATENATE",
    "COUNT",
    "COUNTA",
    "COUNTBLANK",
    "COUNTIFS",
    "DEVSQ",
    "FILTER",
    "FLOOR",
    "FLOOR.MATH",
    "GCD",
    "GEOMEAN",
    "HARMEAN",
    "HSTACK",
    "IFS",
    "IMPRODUCT",
    "IMSUM",
    "LAMBDA",
    "LCM",
    "MAX",
    "MAXA",
    "MEDIAN",
    "MIN",
    "MINA",
    "MODE",
    "MODE.MULT",
    "MODE.SNGL",
    "NPV",
    "OR",
    "PRODUCT",
    "RANDARRAY",
    "ROW",
    "SEQUENCE",
    "SORT",
    "SORTBY",
    "STDEV",
    "STDEV.P",
    "STDEV.S",
    "STDEVA",
    "STDEVP",
    "STDEVPA",
    "SUBTOTAL",
    "SUM",
    "SUMPRODUCT",
    "SUMSQ",
    "SWITCH",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TEXTJOIN",
    "TRANSPOSE",
    "UNIQUE",
    "VALUETOTEXT",
    "VAR",
    "VAR.P",
    "VAR.S",
    "VARA",
    "VARP",
    "VARPA",
    "VSTACK",
    "WRAPCOLS",
    "WRAPROWS",
    "XOR",
];

#[test]
fn every_dispatched_function_survives_an_argument_sweep() {
    let cells = sheet();
    let names = dispatch_names();
    assert!(names.len() > 400, "parsed only {} names", names.len());
    let mut zero_arg_values = Vec::new();
    let mut too_many_values = Vec::new();
    for name in &names {
        // Volatile and slow generators are swept with small inputs only.
        for args in ARGS {
            let text = format!("={name}({args})");
            let Ok(expr) = fparse(&text) else { continue };
            // Set SWEEP_TRACE to find the call that hangs.
            if std::env::var_os("SWEEP_TRACE").is_some() {
                eprintln!("{text}");
            }
            let result = std::panic::catch_unwind(|| evaluate(&expr, &cells));
            assert!(result.is_ok(), "{text} panicked");
            if args.is_empty()
                && !ZERO_ARG_OK.contains(&name.as_str())
                && let Ok(Ok(value)) = &result
                && !matches!(value, Variant::Error(_))
            {
                zero_arg_values.push(format!("{text} => {value:?}"));
            }
        }
        let many = vec!["1"; 300].join(",");
        let text = format!("={name}({many})");
        if let Ok(expr) = fparse(&text) {
            let result = std::panic::catch_unwind(|| evaluate(&expr, &cells));
            assert!(result.is_ok(), "{name} with 300 args panicked");
            if let Ok(Ok(value)) = result
                && !matches!(value, Variant::Error(_))
            {
                too_many_values.push(format!("{name} => {value:?}"));
            }
        }
    }
    // Excel refuses these at entry; elixcee evaluates them to the empty
    // aggregate. Pinned so a new zero-argument success is a conscious choice.
    assert_eq!(
        zero_arg_values,
        [
            "=AND() => Boolean(true)",
            "=CONCAT() => Str(\"\")",
            "=CONCATENATE() => Str(\"\")",
            "=COUNT() => Integer(0)",
            "=COUNTA() => Integer(0)",
            "=COUNTBLANK() => Integer(0)",
            "=LAMBDA() => Str(\"#LAMBDA\")",
            "=MAXA() => Integer(0)",
            "=MINA() => Integer(0)",
            "=OR() => Boolean(false)",
            "=SUM() => Integer(0)",
        ]
    );
    // Fixed-arity functions must reject 300 arguments; only variadic ones
    // (and a few lenient readers) accept them.
    for name in &too_many_values {
        let name = name.split(" =>").next().unwrap();
        assert!(VARIADIC_OK.contains(&name), "{name} accepted 300 arguments");
    }
}
