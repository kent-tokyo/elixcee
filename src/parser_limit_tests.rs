//! Hostile input must end in a parse error, never a stack overflow.

use crate::parser::*;
use crate::vm::Vm;
use elixcee_vba::parser::{MAX_VBA_ELSEIFS, MAX_VBA_OPERATORS};

/// Parses (and runs) on a thread with room for debug frames. A release build
/// needs under 2 MiB for every input below the limits; debug frames are many
/// times larger.
fn on_big_stack(code: String) -> Result<(), String> {
    std::thread::Builder::new()
        .stack_size(64 * 1024 * 1024)
        .spawn(move || {
            let program = parse(&code)?;
            Vm::new().run_sub(&program, "m")
        })
        .unwrap()
        .join()
        .unwrap()
}

fn on_big_stack_parse(code: String) {
    std::thread::Builder::new()
        .stack_size(64 * 1024 * 1024)
        .spawn(move || drop(parse(&code)))
        .unwrap()
        .join()
        .unwrap();
}

fn sub(body: &str) -> String {
    format!("Sub M()\n{body}\nEnd Sub\n")
}

fn repeated(open: &str, mid: &str, close: &str, n: usize) -> String {
    format!("{}{mid}{}", open.repeat(n), close.repeat(n))
}

#[test]
fn deep_nesting_is_a_parse_error() {
    let n = 100_000;
    let cases = [
        format!("x = {}", repeated("(", "1", ")", n)),
        format!("x = {}1", "Not ".repeat(n)),
        format!("x = {}1", "-".repeat(n)),
        format!("x = 2 ^ {}1", "-".repeat(n)),
        format!("x = 1{}", " & 1".repeat(n)),
        format!("x = 1{}", " ^ 2".repeat(n)),
        format!("x = {}", repeated("f(", "1", ")", n)),
        repeated("If 1 Then\n", "x = 1\n", "End If\n", n),
        repeated("For i = 1 To 1\n", "x = 1\n", "Next\n", n),
        format!("If 0 Then\n{}End If", "ElseIf 0 Then\n".repeat(n)),
        format!("Range(\"A1\"){}.Select", ".Offset(1, 0)".repeat(n)),
        format!("Set r = {}", repeated("Union(", "Range(\"A1\")", ")", n)),
    ];
    // The test thread's own 2 MiB is too small for debug frames.
    std::thread::Builder::new()
        .stack_size(16 * 1024 * 1024)
        .spawn(move || {
            for body in cases {
                let head: String = body.chars().take(40).collect();
                assert!(parse(&sub(&body)).is_err(), "{head}");
            }
        })
        .unwrap()
        .join()
        .unwrap();
}

/// A syntax error deep inside nested calls must not make backtracking retry
/// every level (2^60 parses).
#[test]
fn bad_input_inside_nested_calls_returns_quickly() {
    on_big_stack_parse(sub(&format!("x = {}", repeated("f(", "1 1", ")", 60))));
    // Not nested by the parser, so no limit applies.
    on_big_stack_parse(sub(&format!("{}x = 1", "If 1 Then ".repeat(100_000))));
}

/// Every one of these is retried with another grammar at each level, which
/// doubled the time per level before parsing steps were limited.
#[test]
fn backtracking_is_bounded() {
    let cases = [
        "y(".repeat(60),
        format!("x = {}", "y(".repeat(60)),
        format!("x = {}", "(y ".repeat(60)),
        format!("Dim a{}", "(y".repeat(60)),
        format!("x = {}", repeated("y(", "1", ").z", 60)),
        format!("x = {}", "Range(".repeat(60)),
        format!("x = {}", "ws.Cells(y(".repeat(30)),
        // Shape of the input the fuzzer found.
        "dim di(gloi(y (y(y (gl%a (gloi(gloi((y( (gloi(y ".repeat(5),
        format!("With {}\n.x = 1\nEnd With", "y(".repeat(60)),
        format!("If {} Then x = 1", "y(".repeat(60)),
    ];
    for body in cases {
        let head: String = body.chars().take(40).collect();
        let started = std::time::Instant::now();
        on_big_stack_parse(sub(&body));
        let elapsed = started.elapsed();
        assert!(elapsed.as_secs() < 20, "{head}: {elapsed:?}");
    }
}

#[test]
fn input_at_the_limits_parses_and_runs() {
    let cases = [
        format!("x = {}", repeated("(", "1", ")", 60)),
        format!("x = {}1", "Not ".repeat(60)),
        format!("x = 1{}", " + 1".repeat(MAX_VBA_OPERATORS)),
        format!("x = \"\"{}", " & \"a\"".repeat(MAX_VBA_OPERATORS)),
        repeated("If 1 Then\n", "x = 1\n", "End If\n", 60),
        repeated("For i = 1 To 1\n", "x = 1\n", "Next\n", 30),
        format!(
            "If 0 Then\n{}Else\nx = 1\nEnd If",
            "ElseIf 0 Then\n".repeat(MAX_VBA_ELSEIFS)
        ),
    ];
    for body in cases {
        let head: String = body.chars().take(40).collect();
        assert_eq!(on_big_stack(sub(&body)), Ok(()), "{head}");
    }
}
