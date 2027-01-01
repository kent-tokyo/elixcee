use super::*;
use crate::parser;

fn run(code: &str) -> Vm {
    let prog = parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    vm
}

#[test]
fn set_cell_value_invalidates_formula_and_supports_undo() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=1+1").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    vm.set_cell_value(1, 1, Variant::Integer(7)).unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert!(vm.cells().get(&(1, 1)).unwrap().formula.is_none());
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
}

#[test]
fn set_cell_value_rejects_zero_based_coordinates() {
    let mut vm = Vm::new();
    assert!(vm.set_cell_value(0, 1, Variant::Integer(1)).is_err());
    assert!(vm.set_cell_value(1, 0, Variant::Integer(1)).is_err());
    assert!(
        vm.set_cell_value(MAX_WORKSHEET_ROW + 1, 1, Variant::Integer(1))
            .is_err()
    );
    assert!(
        vm.set_cell_value(1, MAX_WORKSHEET_COLUMN + 1, Variant::Integer(1))
            .is_err()
    );
}

#[test]
fn set_cell_formula_rejects_coordinates_outside_the_excel_grid() {
    let mut vm = Vm::new();
    for (row, col) in [
        (0, 1),
        (1, 0),
        (MAX_WORKSHEET_ROW + 1, 1),
        (1, MAX_WORKSHEET_COLUMN + 1),
    ] {
        assert!(vm.set_cell_formula(row, col, "=1").is_err());
        assert!(!vm.cells().contains_key(&(row, col)));
    }
}

#[test]
fn set_cell_formula_rejects_a_protected_sheet() {
    let mut vm = Vm::new();
    vm.xl.protected_sheets.insert("sheet1".to_string());

    let err = vm.set_cell_formula(1, 1, "=1").unwrap_err();

    assert!(err.contains("protected"));
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
}

#[test]
fn vba_cell_write_invalidates_formula_dependencies() {
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));

    let program = parser::parse("Sub MySub()\n    Cells(1, 1).Value = 7\nEnd Sub\n").unwrap();
    vm.run_sub(&program, "MySub").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
}

#[test]
fn test_variable_assignment_integer() {
    assert_eq!(
        run("Sub MySub()\n    a = 42\nEnd Sub\n").variables["a"],
        Variant::Integer(42)
    );
}

#[test]
fn test_variable_assignment_float() {
    assert_eq!(
        run("Sub MySub()\n    x = 1.5\nEnd Sub\n").variables["x"],
        Variant::Float(1.5)
    );
}

#[test]
fn test_variable_assignment_string() {
    assert_eq!(
        run("Sub MySub()\n    s = \"hello\"\nEnd Sub\n").variables["s"],
        Variant::Str("hello".into())
    );
}

#[test]
fn test_cell_write_literal() {
    assert_eq!(
        run("Sub MySub()\n    Cells(1, 1).Value = 100\nEnd Sub\n").get_cell(1, 1),
        Variant::Integer(100)
    );
}

#[test]
fn test_cell_write_from_variable() {
    assert_eq!(
        run("Sub MySub()\n    x = 99\n    Cells(2, 3).Value = x\nEnd Sub\n").get_cell(2, 3),
        Variant::Integer(99)
    );
}

#[test]
fn test_cell_write_string() {
    assert_eq!(
        run("Sub MySub()\n    Cells(1, 2).Value = \"world\"\nEnd Sub\n").get_cell(1, 2),
        Variant::Str("world".into())
    );
}

#[test]
fn test_cell_empty_by_default() {
    assert_eq!(Vm::new().get_cell(1, 1), Variant::Empty);
}

#[test]
fn test_multiple_cells() {
    let vm = run(
        "Sub MySub()\n    Cells(1, 1).Value = 1\n    Cells(1, 2).Value = 2\n    Cells(2, 1).Value = 3\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(3));
}

#[test]
fn test_sub_not_found() {
    let prog = parser::parse("Sub MySub()\nEnd Sub\n").unwrap();
    assert!(Vm::new().run_sub(&prog, "nonexistent").is_err());
}

#[test]
fn test_undefined_variable_error() {
    let prog = parser::parse("Sub MySub()\n    Cells(1, 1).Value = x\nEnd Sub\n").unwrap();
    assert!(Vm::new().run_sub(&prog, "mysub").is_err());
}

#[test]
fn test_calculation_mode_default() {
    assert_eq!(Vm::new().calc_mode, CalculationMode::Automatic);
}

#[test]
// 3.14 is an arbitrary decimal test value for Variant::Float's Display impl, not π.
#[allow(clippy::approx_constant)]
fn test_variant_display() {
    assert_eq!(Variant::Integer(42).to_string(), "42");
    assert_eq!(Variant::Float(3.14).to_string(), "3.14");
    assert_eq!(Variant::Boolean(true).to_string(), "True");
    assert_eq!(Variant::Empty.to_string(), "");
}

// ── Arithmetic ────────────────────────────────────────────────────────────

#[test]
fn test_arithmetic_assignment() {
    let vm =
        run("Sub MySub()\n    a = 3 + 4\n    b = 10 - 3\n    c = 2 * 5\n    d = 10 / 4\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(7));
    assert_eq!(vm.variables["b"], Variant::Integer(7));
    assert_eq!(vm.variables["c"], Variant::Integer(10));
    assert_eq!(vm.variables["d"], Variant::Float(2.5));
}

#[test]
fn test_precedence_mul_over_add() {
    let vm = run("Sub MySub()\n    a = 1 + 2 * 3\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(7));
}

#[test]
fn test_string_concat() {
    let vm = run("Sub MySub()\n    a = \"Hello\" & \" World\"\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Str("Hello World".into()));
}

#[test]
fn test_comparison_result() {
    let vm = run("Sub MySub()\n    a = 5 > 3\n    b = 5 < 3\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(false));
}

// ── For loop ──────────────────────────────────────────────────────────────

#[test]
fn test_for_loop_sum() {
    // sum = 1 + 2 + 3 + 4 + 5 = 15
    let vm = run(
        "Sub MySub()\n    sum = 0\n    For i = 1 To 5\n        sum = sum + i\n    Next i\nEnd Sub\n",
    );
    assert_eq!(vm.variables["sum"], Variant::Integer(15));
}

#[test]
fn test_for_loop_writes_cells() {
    let vm = run(
        "Sub MySub()\n    For i = 1 To 3\n        Cells(i, 1).Value = i\n    Next i\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(3));
}

#[test]
fn test_for_loop_step() {
    let vm = run(
        "Sub MySub()\n    s = 0\n    For i = 0 To 10 Step 2\n        s = s + i\n    Next i\nEnd Sub\n",
    );
    // 0 + 2 + 4 + 6 + 8 + 10 = 30
    assert_eq!(vm.variables["s"], Variant::Integer(30));
}

#[test]
fn test_for_loop_negative_step() {
    let vm = run(
        "Sub MySub()\n    s = 0\n    For i = 5 To 1 Step -1\n        s = s + i\n    Next i\nEnd Sub\n",
    );
    // 5 + 4 + 3 + 2 + 1 = 15
    assert_eq!(vm.variables["s"], Variant::Integer(15));
}

// ── If / Else ─────────────────────────────────────────────────────────────

#[test]
fn test_if_true_branch() {
    let vm = run(
        "Sub MySub()\n    x = 10\n    If x > 5 Then\n        result = 1\n    End If\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(1));
}

#[test]
fn test_if_false_branch_not_taken() {
    let prog = parser::parse(
        "Sub MySub()\n    x = 1\n    If x > 5 Then\n        result = 1\n    End If\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert!(!vm.variables.contains_key("result"));
}

#[test]
fn test_if_else() {
    let vm = run(
        "Sub MySub()\n    x = 3\n    If x > 5 Then\n        result = 1\n    Else\n        result = 0\n    End If\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(0));
}

// ── Do While / Until ──────────────────────────────────────────────────────

#[test]
fn test_do_while_loop() {
    let vm =
        run("Sub MySub()\n    x = 0\n    Do While x < 5\n        x = x + 1\n    Loop\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(5));
}

#[test]
fn test_do_until_loop() {
    let vm =
        run("Sub MySub()\n    x = 0\n    Do Until x >= 5\n        x = x + 1\n    Loop\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(5));
}

#[test]
fn test_do_loop_while_post() {
    // Post-check: body runs at least once even if condition is already false
    let vm =
        run("Sub MySub()\n    x = 99\n    Do\n        x = x + 1\n    Loop While x < 5\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(100));
}

// ── Select Case ───────────────────────────────────────────────────────────

#[test]
fn test_select_case_value() {
    let vm = run(
        "Sub MySub()\n    x = 2\n    Select Case x\n        Case 1\n            r = \"one\"\n        Case 2\n            r = \"two\"\n        Case Else\n            r = \"other\"\n    End Select\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Str("two".into()));
}

#[test]
fn test_select_case_else() {
    let vm = run(
        "Sub MySub()\n    x = 99\n    Select Case x\n        Case 1\n            r = 1\n        Case Else\n            r = 0\n    End Select\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(0));
}

#[test]
fn test_select_case_multi_value() {
    let vm = run(
        "Sub MySub()\n    x = 3\n    Select Case x\n        Case 1, 2\n            r = 12\n        Case 3, 4\n            r = 34\n    End Select\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(34));
}

#[test]
fn test_select_case_is_op() {
    let vm = run(
        "Sub MySub()\n    x = 10\n    Select Case x\n        Case Is > 5\n            r = 1\n        Case Else\n            r = 0\n    End Select\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(1));
}

#[test]
fn test_select_case_range() {
    let vm = run(
        "Sub MySub()\n    x = 3\n    Select Case x\n        Case 1 To 5\n            r = 1\n        Case Else\n            r = 0\n    End Select\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(1));
}

// ── Dim ───────────────────────────────────────────────────────────────────

#[test]
fn test_dim_noop() {
    let vm = run("Sub MySub()\n    Dim x As Integer\n    x = 42\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

// ── With ... End With ─────────────────────────────────────────────────────

#[test]
fn test_with_block() {
    let vm = run(
        "Sub MySub()\n    With Sheet1\n        .Cells(1, 1).Value = 100\n        .Cells(2, 1).Value = 200\n    End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(100));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(200));
}

// ── VBA built-in functions ────────────────────────────────────────────────

#[test]
fn test_vba_int() {
    let vm = run("Sub MySub()\n    a = Int(3.9)\n    b = Int(-3.1)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(3));
    assert_eq!(vm.variables["b"], Variant::Integer(-4));
}

#[test]
fn test_vba_clng() {
    let vm = run("Sub MySub()\n    a = CLng(3.7)\n    b = CLng(-2.5)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(4));
    // -2.5's nearest even integer is -2, not -3 (Rust's own default
    // f64::round() would give -3, away from zero — see
    // test_vba_cint_clng_use_banker_rounding for the full tie-case
    // coverage this single value used to lack an assertion for).
    assert_eq!(vm.variables["b"], Variant::Integer(-2));
}

#[test]
fn test_vba_cint_clng_use_banker_rounding() {
    // Real VBA's CInt/CLng round half-to-even, like Round() — not
    // Rust's own default f64::round() (half-away-from-zero). CInt(0.5)
    // used to be 1, not real VBA's 0.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = CInt(0.5)\n",
        "    b = CInt(1.5)\n",
        "    c = CLng(2.5)\n",
        "    d = CLng(-2.5)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(0));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert_eq!(vm.variables["c"], Variant::Integer(2));
    assert_eq!(vm.variables["d"], Variant::Integer(-2));
}

#[test]
fn test_vba_integer_conversions_reject_values_outside_declared_width() {
    let cases = [
        ("CByte(256)", "Byte"),
        ("CInt(32768)", "Integer"),
        ("CLng(2147483648)", "Long"),
    ];
    for (expression, type_name) in cases {
        let source = format!("Sub MySub()\n    value = {expression}\nEnd Sub\n");
        let prog = parser::parse(&source).unwrap();
        let error = Vm::new().run_sub(&prog, "mysub").unwrap_err();
        assert!(
            error.contains(&format!("{type_name} range")),
            "unexpected error: {error}"
        );
    }
}

#[test]
fn test_vba_fix_truncates_toward_zero() {
    // Fix() truncates toward zero, unlike Int() which floors toward
    // negative infinity — Fix(-3.9) is -3, not -4 (see test_vba_int's
    // Int(-3.1) == -4 for the contrast).
    let vm = run("Sub MySub()\n    a = Fix(3.9)\n    b = Fix(-3.9)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(3));
    assert_eq!(vm.variables["b"], Variant::Integer(-3));
}

#[test]
fn test_vba_sgn() {
    let vm = run("Sub MySub()\n    a = Sgn(-5)\n    b = Sgn(5)\n    c = Sgn(0)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(-1));
    assert_eq!(vm.variables["b"], Variant::Integer(1));
    assert_eq!(vm.variables["c"], Variant::Integer(0));
}

#[test]
fn test_vba_round_uses_banker_rounding_unlike_worksheetfunction_round() {
    // Real VBA's own Round() rounds half-to-even; WorksheetFunction.Round
    // (Excel's ROUND() formula) rounds half-away-from-zero — genuinely
    // different functions, not aliases. `Round(2.5)` == 2 (nearest even),
    // not 3 (which is what WorksheetFunction.Round(2.5) gives).
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = Round(3.14159)\n",
        "    b = Round(-1.5)\n",
        "    c = Round(2.5)\n",
        "    d = Round(0.125, 2)\n",
        "    e = Application.WorksheetFunction.Round(2.5)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(3));
    assert_eq!(vm.variables["b"], Variant::Integer(-2));
    assert_eq!(vm.variables["c"], Variant::Integer(2));
    assert_eq!(vm.variables["d"], Variant::Float(0.12));
    assert_eq!(vm.variables["e"], Variant::Integer(3));
}

#[test]
fn test_vba_round_rejects_negative_digits() {
    // Unlike WorksheetFunction.Round/Excel's ROUND(), real VBA's own
    // Round() errors on a negative digit count rather than rounding
    // left of the decimal point.
    let prog = parser::parse("Sub MySub()\n    a = Round(1234.5, -2)\nEnd Sub\n").unwrap();
    let err = Vm::new().run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Invalid procedure call or argument");
}

#[test]
fn test_vba_date_now_time_return_real_values_not_a_debug_string() {
    // Used to return a Rust debug-formatted `SystemTime { tv_sec: ...
    // }` string regardless of which of the three was called — visibly
    // wrong, not just imprecise. `Date()` must round-trip through the
    // same Excel-serial epoch math the formula engine's own NOW() uses
    // (25569 == Excel serial of 1970-01-01), matching the real system
    // clock; `Time()`/`Now()` must at least be numerically-plausible
    // Doubles (0.0..1.0 for Time, an Excel-serial-plus-fraction value
    // for Now), not a debug string, even though `Variant::Date` being
    // whole-day-only means their `TypeName` can't be "Date" here (a
    // disclosed, separate gap — see ROADMAP.md).
    let vm = run(concat!(
        "Sub MySub()\n",
        "    d = Date()\n",
        "    dt = TypeName(Date())\n",
        "    t = Time()\n",
        "    n = Now()\n",
        "End Sub\n",
    ));
    let expected_serial = unix_epoch_days() as i64 + 25569;
    assert_eq!(vm.variables["d"], Variant::Date(expected_serial));
    assert_eq!(vm.variables["dt"], Variant::Str("Date".into()));
    match vm.variables["t"] {
        Variant::Float(f) => assert!((0.0..1.0).contains(&f), "Time() out of range: {f}"),
        ref other => panic!("expected Variant::Float, got {other:?}"),
    }
    match vm.variables["n"] {
        Variant::Float(f) => assert!(f > 25569.0, "Now() looks wrong: {f}"),
        ref other => panic!("expected Variant::Float, got {other:?}"),
    }
}

#[test]
fn test_vba_date_now_time_work_without_parens() {
    // Real VBA allows omitting `()` on these three zero-arg functions.
    // `Expr::Var("date")` used to always hit "Undefined variable" — a
    // bare identifier only recognized these three as a fallback after
    // failing the ordinary variable/constant lookups, so this doesn't
    // risk masking a genuine variable-name typo as a function call.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    d = Date\n",
        "    dt = TypeName(Date)\n",
        "    t = Time\n",
        "    n = Now\n",
        "End Sub\n",
    ));
    let expected_serial = unix_epoch_days() as i64 + 25569;
    assert_eq!(vm.variables["d"], Variant::Date(expected_serial));
    assert_eq!(vm.variables["dt"], Variant::Str("Date".into()));
    assert!(matches!(vm.variables["t"], Variant::Float(_)));
    assert!(matches!(vm.variables["n"], Variant::Float(_)));
}

#[test]
fn test_undefined_variable_typo_still_errors_after_date_now_time_fallback() {
    // The new "date"/"now"/"time" bare-identifier fallback must not
    // swallow a genuine undefined-variable typo into some other
    // behavior — anything else still hits the same error as before.
    let prog = parser::parse("Sub MySub()\n    x = someUndefinedVar\nEnd Sub\n").unwrap();
    let err = Vm::new().run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Undefined variable: 'someundefinedvar'");
}

#[test]
fn test_vba_cbool() {
    // CBool used to be grouped with CLng/CInt and return a
    // Variant::Integer via numeric coercion — CBool("True") then tried
    // to parse "True" as a number and errored. It must return a real
    // Variant::Boolean, and a literal "True"/"False" string must not
    // go through numeric parsing at all.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = CBool(\"True\")\n",
        "    b = CBool(\"False\")\n",
        "    c = CBool(5)\n",
        "    d = CBool(0)\n",
        "    t = TypeName(CBool(5))\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(false));
    assert_eq!(vm.variables["c"], Variant::Boolean(true));
    assert_eq!(vm.variables["d"], Variant::Boolean(false));
    assert_eq!(vm.variables["t"], Variant::Str("Boolean".into()));
}

#[test]
fn test_vba_len() {
    let vm = run("Sub MySub()\n    a = Len(\"Hello\")\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(5));
}

#[test]
fn test_vba_str_reserves_a_leading_space_unlike_cstr() {
    // Real VBA's Str() reserves a leading space for the sign position
    // on a non-negative number (Str(459) is " 459") -- a real behavior
    // difference from CStr(459) == "459", not an alias of it. Both used
    // to share one arm with no space.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = Str(459)\n",
        "    b = Str(-459)\n",
        "    c = CStr(459)\n",
        "    d = Str(0)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Str(" 459".into()));
    assert_eq!(vm.variables["b"], Variant::Str("-459".into()));
    assert_eq!(vm.variables["c"], Variant::Str("459".into()));
    assert_eq!(vm.variables["d"], Variant::Str(" 0".into()));
}

#[test]
fn test_vba_mid_left_right() {
    let vm = run(
        "Sub MySub()\n    a = Mid(\"Hello\", 2, 3)\n    b = Left(\"Hello\", 3)\n    c = Right(\"Hello\", 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Str("ell".into()));
    assert_eq!(vm.variables["b"], Variant::Str("Hel".into()));
    assert_eq!(vm.variables["c"], Variant::Str("lo".into()));
}

#[test]
fn test_vba_ucase_lcase() {
    let vm = run("Sub MySub()\n    a = UCase(\"hello\")\n    b = LCase(\"WORLD\")\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Str("HELLO".into()));
    assert_eq!(vm.variables["b"], Variant::Str("world".into()));
}

#[test]
fn test_vba_not_and_bool() {
    let vm = run("Sub MySub()\n    a = Not True\n    b = Not False\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(false));
    assert_eq!(vm.variables["b"], Variant::Boolean(true));
}

#[test]
fn test_vba_not_is_bitwise_on_numbers() {
    // Real VBA: `Not 5` is `-6` (bitwise complement), not `False` from a
    // truthy coercion — and combining it with the already-bitwise `And`
    // must round-trip to a consistent result: `Not 5 And 3` == 2.
    let vm = run("Sub MySub()\n    a = Not 5\n    b = Not 5 And 3\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(-6));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
}

// ── ElseIf ───────────────────────────────────────────────────────────────

#[test]
fn test_elseif_chain() {
    let vm = run(
        "Sub MySub()\n    x = 7\n    If x > 10 Then\n        r = 1\n    ElseIf x > 5 Then\n        r = 2\n    Else\n        r = 3\n    End If\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(2));
}

#[test]
fn test_single_line_if_end_to_end() {
    // The exact shape found unparseable in the 581-scenario VBA corpus
    // (arrays_0007..0010) while verifying the comma-Dim fix: a
    // single-line `If cond Then stmt` with no `End If`, used as a
    // running-max accumulator inside a loop.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim arr(3) As Double\n",
        "    arr(0) = 2\n",
        "    arr(1) = 9\n",
        "    arr(2) = 4\n",
        "    arr(3) = 1\n",
        "    Dim i As Integer, m As Double\n",
        "    m = arr(0)\n",
        "    For i = 1 To 3\n",
        "        If arr(i) > m Then m = arr(i)\n",
        "    Next i\n",
        "    result = m\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Float(9.0));
}

#[test]
fn test_single_line_if_else_end_to_end() {
    let vm = run("Sub MySub()\n    x = 3\n    If x > 10 Then y = 1 Else y = 2\nEnd Sub\n");
    assert_eq!(vm.variables["y"], Variant::Integer(2));
}

#[test]
fn test_single_line_if_exit_sub_actually_exits() {
    // Routing `Exit Sub` through the generic identifier-statement parser
    // (as if it were a bare, unrecognized identifier) would silently
    // no-op it instead of exiting — the statement after the single-line
    // If would then wrongly still run. `y` must stay unset.
    let vm = run("Sub MySub()\n    x = 1\n    If x > 0 Then Exit Sub\n    y = 99\nEnd Sub\n");
    assert!(!vm.variables.contains_key("y"));
}

#[test]
fn test_single_line_if_exit_sub_then_else_on_one_line() {
    // `If cond Then Exit Sub Else stmt` — makes sure parse_exit's own
    // fixed-arity `consume_ident()` (for the Exit target) doesn't
    // swallow a following `Else` the way GoTo's label parse could.
    let exits =
        run("Sub MySub()\n    x = 5\n    If x > 0 Then Exit Sub Else y = 1\n    y = 2\nEnd Sub\n");
    assert!(!exits.variables.contains_key("y"));

    let takes_else =
        run("Sub MySub()\n    x = -1\n    If x > 0 Then Exit Sub Else y = 1\n    z = y\nEnd Sub\n");
    assert_eq!(takes_else.variables["y"], Variant::Integer(1));
    assert_eq!(takes_else.variables["z"], Variant::Integer(1));
}

#[test]
fn test_single_line_if_supports_range_cells_and_msgbox_branches() {
    // Before parse_single_line_if_branch was refactored to share
    // parse_simple_stmt_no_eol with block-form parse_stmt, only
    // identifier-led statements were recognized inline -- `Range(...)`/
    // `Cells(...)`/`MsgBox`/etc. are their own dedicated keyword arms in
    // block-form VBA, not covered by parse_ident_stmt's generic
    // name(args)/name(args)=value dispatch. `Range("A1").Value = 1`
    // specifically mis-parsed as an array write to a variable literally
    // named "range" with index "A1", which then failed trying to
    // convert the string "A1" to a number -- found by
    // compat/vba-semantics/ on exactly this shape, not by source audit.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    x = -1\n",
        "    If x > 0 Then Exit Sub Else Range(\"A1\").Value = 1\n",
        "    If x < 0 Then Cells(1, 2).Value = 42\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1)); // A1
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(42)); // B1
}

#[test]
fn test_single_line_if_supports_with_dot_branches() {
    // parse_stmt gained a Tok::Dot arm (parse_with_dot_stmt) when the runtime With
    // stack replaced the old With-body-only parse-time special case, but
    // parse_single_line_if_branch's own dispatch only checked Tok::Ident and was never
    // updated to match -- so a bare `.member` branch inside a single-line If nested in
    // a With body (`If cond Then .Value = x`) silently degraded to Stmt::Unsupported:
    // no parse error, but the assignment never ran. Same bug *class* as the
    // Range()/Cells() gap above (a single-line-If branch dispatch lagging behind
    // block-form parse_stmt's own statement coverage), found by manual testing while
    // integrating the With-stack work, not by either subagent's own test suite.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    With Range(\"A1\")\n",
        "        .Value = 5\n",
        "        If .Value > 0 Then .Value = .Value + 1\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(6)); // A1
}

#[test]
fn test_single_line_if_assigns_variable_named_after_a_block_keyword() {
    // parse_stmt's "bare `name = ...` is always assignment" override must fire before
    // the block-construct keyword dispatch even when reached via
    // parse_single_line_if_branch -> parse_simple_stmt_no_eol, not just via block-form
    // parse_stmt directly (the shape prop_vba_assignment_parses covers). `do`/`select`/
    // etc. as a variable name is unusual, but the single-line-If path shares the same
    // dispatch table, so a fix that only covers one caller and not the other would be
    // incomplete.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    x = 1\n",
        "    If x > 0 Then do = 5\n",
        "    Range(\"A1\").Value = do\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(5)); // A1
}

#[test]
fn test_boolean_true_is_negative_one_in_arithmetic() {
    // VBA represents True as -1 internally (CInt(True) = -1), distinct from Excel
    // worksheet formula semantics (TRUE = 1 in a =TRUE+1 cell formula, unrelated code
    // path in formula::eval, intentionally left untouched). Found via the
    // vba-semantics suite's operator-coercion matrix: to_f64 previously coerced
    // Variant::Boolean(true) to 1.0, giving True + 5 = 6 instead of VBA's documented 4.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"A1\").Value = True + 5\n",
        "    Range(\"A2\").Value = CInt(True)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(-1));
}

#[test]
fn test_worksheet_function_boolean_coercion_uses_excel_not_vba_semantics() {
    // WorksheetFunction.* bridges into Excel's own calculation engine, so its Boolean
    // coercion matches a worksheet formula (TRUE=1), not VBA's own True=-1 -- fixing
    // to_f64 for VBA's own arithmetic (see test_boolean_true_is_negative_one_in_arithmetic)
    // silently changed this too, since flat_nums/eval_wsf used to share that same
    // function. WorksheetFunction.Sum(True, True) must stay 2, not become -2.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"A1\").Value = WorksheetFunction.Sum(True, True)\n",
        "    Range(\"A2\").Value = True + True\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(-2));
}

#[test]
fn test_empty_equals_zero_and_empty_string() {
    // Documented VBA equality rule: Empty numeric-compares as 0, string-compares as ""
    // -- vba_cmp (used for </>) already applied this via to_f64's Empty=>0.0 arm, but
    // vba_eq (used for =/<>) fell through to its catch-all `false` for e.g. `0 = Empty`,
    // an inconsistency between = and < on the exact same operand pair. Found via the
    // vba-semantics suite's comparison-coercion matrix.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim r1, r2, r3\n",
        "    Range(\"A1\").Value = (0 = r1)\n",
        "    Range(\"A2\").Value = (r2 = \"\")\n",
        "    Range(\"A3\").Value = (1 = r3)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(2, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(3, 1), Variant::Boolean(false));
}

#[test]
fn test_single_line_if_goto_actually_jumps() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    x = 1\n",
        "    If x > 0 Then GoTo Skip\n",
        "    y = 99\n",
        "Skip:\n",
        "    z = 1\n",
        "End Sub\n",
    ));
    assert!(!vm.variables.contains_key("y"));
    assert_eq!(vm.variables["z"], Variant::Integer(1));
}

// ── Exit ─────────────────────────────────────────────────────────────────

#[test]
fn test_exit_for() {
    let vm = run(
        "Sub MySub()\n    s = 0\n    For i = 1 To 10\n        If i > 3 Then\n            Exit For\n        End If\n        s = s + i\n    Next i\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Integer(6)); // 1+2+3
}

#[test]
fn test_exit_do() {
    let vm = run(
        "Sub MySub()\n    x = 0\n    Do\n        x = x + 1\n        If x >= 5 Then\n            Exit Do\n        End If\n    Loop While x < 100\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(5));
}

// ── On Error Resume Next ──────────────────────────────────────────────────

#[test]
fn test_on_error_resume_next() {
    let vm =
        run("Sub MySub()\n    On Error Resume Next\n    a = 1\n    b = 2\n    a = 1\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(1));
}

#[test]
fn test_on_error_goto_label() {
    // On Error GoTo jumps to the label when an error occurs
    let code = concat!(
        "Sub MySub()\n",
        "    On Error GoTo ErrH\n",
        "    x = 1\n",
        "    Cells(0, 0).Value = 1\n", // invalid cell → error
        "    x = 99\n",                // should be skipped
        "    Exit Sub\n",
        "ErrH:\n",
        "    handled = 1\n",
        "End Sub\n",
    );
    let vm = run(code);
    assert_eq!(vm.variables["x"], Variant::Integer(1)); // set before error
    assert!(!vm.variables.contains_key("x") || vm.variables["x"] != Variant::Integer(99)); // not 99
    assert_eq!(vm.variables["handled"], Variant::Integer(1)); // handler ran
}

#[test]
fn resume_label_and_resume_next_restore_the_handler() {
    let vm = run(r#"
Sub MySub()
    On Error GoTo Recovery
    firstError = False
    zero = 0
    first = 6 / zero
    Exit Sub
ContinueWork:
    Range("A2").Value = Err.Number
    second = 6 / zero
    Range("A4").Value = Err.Number
    Exit Sub
Recovery:
    If firstError Then
        Range("A3").Value = Err.Number
        Resume Next
    End If
    firstError = True
    Range("A1").Value = Err.Number
    Resume ContinueWork
End Sub
"#);
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(11));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(0));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(11));
    assert_eq!(vm.get_cell(4, 1), Variant::Integer(0));
}

#[test]
fn disabling_error_handling_clears_err() {
    let vm = run(r#"
Sub MySub()
    On Error Resume Next
    Err.Raise 13
    Range("A1").Value = Err.Number
    On Error GoTo 0
    Range("A2").Value = Err.Number
End Sub
"#);
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(13));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(0));
}

#[test]
fn vba_numeric_conversion_accepts_japanese_width_and_grouping() {
    let program = parser::parse(
        r#"
Sub MySub()
    Range("A1").Value = CDbl("１，２３４．５")
    Range("A2").Value = CDbl("(￥1,234.5)")
    Range("A3").Value = CInt(" １，２３４ ")
    Range("A4").Value = IsNumeric("1,234円")
    Range("A5").Value = "date:" & CStr(DateSerial(2026, 12, 3))
    On Error Resume Next
    n = CDbl("不明")
    Range("A6").Value = Err.Number
End Sub
"#,
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.vba.formula_locale = formula::FormulaLocale::JaJp;
    vm.run_sub(&program, "MySub").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Float(1234.5));
    assert_eq!(vm.get_cell(2, 1), Variant::Float(-1234.5));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(1234));
    assert_eq!(vm.get_cell(4, 1), Variant::Boolean(false));
    assert_eq!(vm.get_cell(5, 1), Variant::Str("date:2026/12/03".into()));
    assert_eq!(vm.get_cell(6, 1), Variant::Integer(13));
}

// ── Err.Number / Err.Description / Err.Clear / Err.Raise ────────────────

#[test]
fn err_number_is_zero_before_any_error() {
    let vm = run("Sub MySub()\n    n = Err.Number\n    d = Err.Description\nEnd Sub\n");
    assert_eq!(vm.variables["n"], Variant::Integer(0));
    assert_eq!(vm.variables["d"], Variant::Str(String::new().into()));
}

#[test]
fn on_error_resume_next_records_a_confirmed_vba_error_number() {
    // Division by zero is real VBA error 11 — see classify_vba_error_number.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    x = 1 / 0\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(11));
    assert_eq!(vm.variables["d"], Variant::Str("Division by zero".into()));
}

#[test]
fn err_clear_resets_every_err_property() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Err.Raise 513, \"MySource\", \"custom text\", \"help.chm\", 100\n",
        "    Err.Clear\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "    s = Err.Source\n",
        "    h = Err.HelpFile\n",
        "    c = Err.HelpContext\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(0));
    assert_eq!(vm.variables["d"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["s"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["h"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["c"], Variant::Integer(0));
}

#[test]
fn err_source_help_file_help_context_are_empty_zero_for_an_internally_raised_error() {
    // This project doesn't model a VBA project/class name, so an
    // error the VM itself raises (not via Err.Raise) never populates
    // Source/HelpFile/HelpContext with anything but their zero values.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    x = 1 / 0\n",
        "    s = Err.Source\n",
        "    h = Err.HelpFile\n",
        "    c = Err.HelpContext\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["s"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["h"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["c"], Variant::Integer(0));
}

#[test]
fn err_raise_with_only_a_number_fills_in_the_default_description() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Err.Raise 5\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(5));
    assert_eq!(
        vm.variables["d"],
        Variant::Str("Invalid procedure call or argument".into())
    );
}

#[test]
fn err_raise_skipped_source_does_not_get_read_as_description() {
    // `Err.Raise Number, , Description` — the idiomatic way to skip
    // Source. A positional-args-without-skip-support implementation
    // would misread "custom text" as Source, not Description.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Err.Raise 513, , \"custom text\"\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(513));
    assert_eq!(vm.variables["d"], Variant::Str("custom text".into()));
}

#[test]
fn err_raise_with_explicit_source_and_description() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Err.Raise 513, \"MySource\", \"custom text\"\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "    s = Err.Source\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(513));
    assert_eq!(vm.variables["d"], Variant::Str("custom text".into()));
    assert_eq!(vm.variables["s"], Variant::Str("MySource".into()));
}

#[test]
fn err_raise_with_all_five_arguments_fills_in_every_err_property() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Err.Raise 513, \"MySource\", \"custom text\", \"help.chm\", 100\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "    s = Err.Source\n",
        "    h = Err.HelpFile\n",
        "    c = Err.HelpContext\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(513));
    assert_eq!(vm.variables["d"], Variant::Str("custom text".into()));
    assert_eq!(vm.variables["s"], Variant::Str("MySource".into()));
    assert_eq!(vm.variables["h"], Variant::Str("help.chm".into()));
    assert_eq!(vm.variables["c"], Variant::Integer(100));
}

#[test]
fn err_raise_skipped_help_file_does_not_get_read_as_help_context() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Err.Raise 513, \"MySource\", \"custom text\", , 100\n",
        "    h = Err.HelpFile\n",
        "    c = Err.HelpContext\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["h"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["c"], Variant::Integer(100));
}

#[test]
fn on_error_goto_handler_sees_err_number_from_the_error_that_triggered_it() {
    let code = concat!(
        "Sub MySub()\n",
        "    On Error GoTo ErrH\n",
        "    x = 1 / 0\n",
        "    Exit Sub\n",
        "ErrH:\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "End Sub\n",
    );
    let vm = run(code);
    assert_eq!(vm.variables["n"], Variant::Integer(11));
    assert_eq!(vm.variables["d"], Variant::Str("Division by zero".into()));
}

#[test]
fn err_raise_propagates_when_no_on_error_handler_is_active() {
    let prog = parser::parse("Sub MySub()\n    Err.Raise 513, , \"boom\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "boom");
}

#[test]
fn uncaught_err_raise_exposes_structured_error_evidence() {
    let prog = parser::parse(
        "Sub MySub()\n    Err.Raise 513, \"MySource\", \"boom\", \"help.chm\", 42\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    assert_eq!(vm.run_sub(&prog, "mysub").unwrap_err(), "boom");
    assert_eq!(
        vm.take_error_evidence(),
        Some(ErrorEvidence {
            number: 513,
            description: "boom".to_string(),
            source: "MySource".to_string(),
            help_file: "help.chm".to_string(),
            help_context: 42,
        })
    );
}

#[test]
fn a_raise_caught_inside_a_called_sub_does_not_leak_its_number_into_a_later_unrelated_error() {
    // `pending_raised_error` is a single Vm-wide slot (not scoped per
    // call frame, unlike `On Error`'s own mode — see `CallFrame`).
    // Helper gets a fresh, `Disabled` frame of its own (real VBA: error
    // handling doesn't inherit into a callee), so `Err.Raise 9` isn't
    // caught inside Helper's own body — it propagates out and is caught
    // by MySub's still-active `On Error Resume Next` at the `Call
    // Helper()` statement itself, in MySub's own frame. This confirms
    // `pending_raised_error` doesn't survive past the `Err.Raise` it
    // belongs to either way: the later, unrelated division error must
    // still report its own number (11), not 9.
    let prog = parser::parse(concat!(
        "Sub Helper()\n",
        "    Err.Raise 9\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Call Helper()\n",
        "    x = 1 / 0\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.variables["n"], Variant::Integer(11));
}

#[test]
fn on_error_resume_next_in_the_caller_does_not_resume_the_rest_of_a_failed_callees_body() {
    // Deliberate behavior change from the old Vm-wide `on_error_resume_next`
    // flag: previously the catch fired inside `exec_stmt`, *inside Child's
    // own body*, so Child's remaining statements kept running after the
    // error. Real VBA does not work that way — `On Error Resume Next` set
    // in MySub does not extend into Child's frame (Child has no handler of
    // its own), so the error propagates out of Child entirely and is only
    // caught at the `Call Child()` statement in MySub. Child's own
    // remaining statements after the failing line must NOT run.
    let vm = run(concat!(
        "Sub Child()\n",
        "    x = 1 / 0\n",
        "    aftertheerror = \"did it run\"\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    Call Child()\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ));
    assert!(!vm.variables.contains_key("aftertheerror"));
    assert_eq!(vm.variables["n"], Variant::Integer(11));
}

#[test]
fn err_number_is_a_real_variable_named_err_is_still_a_plain_variable() {
    // `err` with no `.Number`/`.Description`/`.Clear`/`.Raise` suffix is
    // an ordinary user variable — the Err-object parsing only guards on
    // those exact member names, never a bare `err`.
    let vm = run("Sub MySub()\n    err = 42\nEnd Sub\n");
    assert_eq!(vm.variables["err"], Variant::Integer(42));
}

// ── Call-frame On Error scoping ──────────────────────────────────────
// The bug this phase's call-frame rework fixes: `on_error_goto_label`
// used to be a single Vm-wide field, so a callee's own `exec_body`
// could see a caller's still-set label and try (and fail) to resolve
// it against the callee's own body instead of letting the error
// propagate to where the label actually lives.

#[test]
fn on_error_goto_in_a_caller_catches_an_error_raised_inside_a_called_sub() {
    let vm = run(concat!(
        "Sub Child()\n",
        "    x = 1 / 0\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    Call Child()\n",
        "    result = \"not reached\"\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(11));
    assert_eq!(vm.variables["d"], Variant::Str("Division by zero".into()));
    assert!(!vm.variables.contains_key("result"));
}

#[test]
fn a_callees_own_handler_catches_its_own_error_without_involving_the_caller() {
    let vm = run(concat!(
        "Sub Child()\n",
        "    On Error GoTo ChildHandler\n",
        "    y = 1 / 0\n",
        "    Exit Sub\n",
        "ChildHandler:\n",
        "    Cells(1, 1).Value = Err.Number\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    Call Child()\n",
        "    parentreached = True\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    parentcaught = True\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(11));
    assert_eq!(vm.variables["parentreached"], Variant::Boolean(true));
    assert!(!vm.variables.contains_key("parentcaught"));
}

#[test]
fn a_second_failure_inside_a_callees_own_handler_propagates_to_the_caller() {
    // A GoTo handler is consumed the moment it fires (real VBA: without
    // a fresh On Error inside the handler itself, a second failure
    // there isn't caught again by the same handler).
    let vm = run(concat!(
        "Sub Child()\n",
        "    On Error GoTo ChildHandler\n",
        "    y = 1 / 0\n",
        "    Exit Sub\n",
        "ChildHandler:\n",
        "    z = 1 / 0\n",
        "    afterseconderror = \"not reached\"\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    Call Child()\n",
        "    result = \"not reached\"\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(11));
    assert!(!vm.variables.contains_key("afterseconderror"));
    assert!(!vm.variables.contains_key("result"));
}

#[test]
fn on_error_goto_0_inside_a_callee_disables_only_that_callees_own_frame() {
    let vm = run(concat!(
        "Sub Child()\n",
        "    On Error GoTo ChildHandler\n",
        "    On Error GoTo 0\n",
        "    y = 1 / 0\n",
        "    Exit Sub\n",
        "ChildHandler:\n",
        "    childcaught = True\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    Call Child()\n",
        "    result = \"not reached\"\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ));
    assert!(!vm.variables.contains_key("childcaught"));
    assert_eq!(vm.variables["n"], Variant::Integer(11));
}

#[test]
fn on_error_resume_next_does_not_leak_into_a_sibling_procedure() {
    let prog = parser::parse(concat!(
        "Sub SiblingA()\n",
        "    On Error Resume Next\n",
        "    a = 1 / 0\n",
        "    acaught = Err.Number\n",
        "End Sub\n",
        "Sub SiblingB()\n",
        "    b = 1 / 0\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    Call SiblingA()\n",
        "    Call SiblingB()\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    // If SiblingA's Resume Next had leaked into SiblingB, this would
    // succeed instead (SiblingB's division silently swallowed too).
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Division by zero");
}

#[test]
fn recursive_calls_do_not_share_an_on_error_mode_across_frames() {
    let prog = parser::parse(concat!(
        "Sub Recur(n)\n",
        "    If n = 0 Then\n",
        "        On Error Resume Next\n",
        "        z = 1 / 0\n",
        "        zcaught = Err.Number\n",
        "    Else\n",
        "        Call Recur(n - 1)\n",
        "        y = 1 / 0\n",
        "    End If\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    Call Recur(2)\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    // If n=0's Resume Next had leaked into n=1's own frame, n=1's own
    // `y = 1 / 0` would be silently swallowed too and the whole call
    // would succeed instead of propagating.
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Division by zero");
}

#[test]
fn a_raise_with_all_five_arguments_inside_a_called_sub_reaches_the_callers_handler_intact() {
    let vm = run(concat!(
        "Sub Child()\n",
        "    Err.Raise 513, \"MySource\", \"custom text\", \"help.chm\", 100\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    Call Child()\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    n = Err.Number\n",
        "    d = Err.Description\n",
        "    s = Err.Source\n",
        "    h = Err.HelpFile\n",
        "    c = Err.HelpContext\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(513));
    assert_eq!(vm.variables["d"], Variant::Str("custom text".into()));
    assert_eq!(vm.variables["s"], Variant::Str("MySource".into()));
    assert_eq!(vm.variables["h"], Variant::Str("help.chm".into()));
    assert_eq!(vm.variables["c"], Variant::Integer(100));
}

#[test]
fn a_function_call_propagates_its_error_to_the_caller_the_same_way_a_sub_call_does() {
    let vm = run(concat!(
        "Function Child()\n",
        "    x = 1 / 0\n",
        "End Function\n",
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    y = Child()\n",
        "    result = \"not reached\"\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(11));
    assert!(!vm.variables.contains_key("result"));
}

#[test]
fn test_goto_unconditional() {
    let code = concat!(
        "Sub MySub()\n",
        "    a = 1\n",
        "    GoTo Skip\n",
        "    a = 99\n", // should be skipped
        "Skip:\n",
        "    b = 2\n",
        "End Sub\n",
    );
    let vm = run(code);
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert!(!vm.variables.contains_key("a") || vm.variables["a"] != Variant::Integer(99));
}

// ── UDT / Record field access ─────────────────────────────────────────────

#[test]
fn test_record_field_write_read() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    p.x = 3\n",
        "    p.y = 4\n",
        "    result = p.x + p.y\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(7));
}

#[test]
fn test_record_unset_field_is_empty() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    p.x = 10\n",
        "    result = p.y\n", // p.y not set → Empty → 0 in arithmetic
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Empty);
}

#[test]
fn test_record_field_in_arithmetic() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    pt.x = 3.0\n",
        "    pt.y = 4.0\n",
        "    dist = pt.x * pt.x + pt.y * pt.y\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["dist"], Variant::Integer(25)); // 9+16=25, whole numbers
}

#[test]
fn test_multiple_records() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a.val = 10\n",
        "    b.val = 20\n",
        "    total = a.val + b.val\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["total"], Variant::Integer(30));
}

// ── For Each ─────────────────────────────────────────────────────────────

#[test]
fn test_for_each_range() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = 20\n    Cells(3,1).Value = 30\n    total = 0\n    For Each cell In Range(\"A1:A3\")\n        total = total + cell\n    Next cell\nEnd Sub\n",
    );
    assert_eq!(vm.variables["total"], Variant::Integer(60));
}

// ── Function + Call ───────────────────────────────────────────────────────

#[test]
fn test_function_parsed_and_call_sub() {
    let prog = parser::parse("Function Double(x)\n    Double = x * 2\nEnd Function\nSub MySub()\n    Call Double(21)\nEnd Sub\n").unwrap();
    assert_eq!(prog.funcs[0].name, "double");
    assert_eq!(prog.funcs[0].params, vec!["x"]);
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
}

#[test]
fn test_function_return_value_in_expr() {
    let vm = run(
        "Function Square(n)\n    Square = n * n\nEnd Function\nSub MySub()\n    result = Square(7)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(49));
}

#[test]
fn test_function_return_value_nested() {
    let vm = run(
        "Function Add(a, b)\n    Add = a + b\nEnd Function\nSub MySub()\n    x = Add(3, 4) + Add(1, 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(10));
}

#[test]
fn test_function_recursive() {
    // Factorial: 5! = 120
    let vm = run(
        "Function Fact(n)\n    If n <= 1 Then\n        Fact = 1\n    Else\n        Fact = n * Fact(n - 1)\n    End If\nEnd Function\nSub MySub()\n    result = Fact(5)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(120));
}

#[test]
fn test_function_in_cell_write() {
    let vm = run(
        "Function Double(x)\n    Double = x * 2\nEnd Function\nSub MySub()\n    Cells(1, 1).Value = Double(21)\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
}

#[test]
fn test_call_sub_with_args() {
    let prog = parser::parse("Sub FillRow(rowNum, val)\n    Cells(rowNum, 1).Value = val\nEnd Sub\nSub MySub()\n    Call FillRow(3, 99)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(99));
}

#[test]
fn module_level_const_is_read_only_and_available_to_procedures() {
    let vm = run(
        "Option Explicit\nPublic Const MaxRetries As Integer = 3\nSub MySub()\n    result = MaxRetries + 1\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(4));

    let mut vm = Vm::new();
    let program = parser::parse(
        "Const MaxRetries As Integer = 3\nSub MySub()\n    MaxRetries = 4\nEnd Sub\n",
    )
    .unwrap();
    let error = vm.run_sub(&program, "MySub").unwrap_err();
    assert!(error.contains("constant is read-only"), "{error}");
}

#[test]
fn static_local_value_survives_repeated_procedure_calls() {
    let vm = run(
        "Sub Counter()\n    Static count As Long\n    count = count + 1\n    Cells(1, 1).Value = count\nEnd Sub\nSub MySub()\n    Call Counter()\n    Call Counter()\n    result = Cells(1, 1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(2));
}

#[test]
fn explicit_byref_scalar_argument_writes_back_to_the_caller() {
    let vm = run(
        "Sub AddInto(ByRef value As Integer, ByVal amount As Integer)\n    value = value + amount\nEnd Sub\nSub MySub()\n    total = 5\n    Call AddInto(total, 7)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["total"], Variant::Integer(12));
}

#[test]
fn duplicate_byref_arguments_share_the_caller_storage() {
    let vm = run(
        "Sub AddBoth(ByRef first As Integer, ByRef second As Integer)\n    first = first + 1\n    second = second + 1\nEnd Sub\nSub MySub()\n    total = 0\n    Call AddBoth(total, total)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["total"], Variant::Integer(2));
}

#[test]
fn nested_byref_calls_do_not_clobber_same_named_outer_parameter() {
    let vm = run(
        "Sub Inner(ByRef value As Integer)\n    value = 20\nEnd Sub\nSub Outer(ByRef value As Integer)\n    other = 10\n    Call Inner(other)\n    value = value + 1\nEnd Sub\nSub MySub()\n    total = 1\n    Call Outer(total)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["total"], Variant::Integer(2));
}

#[test]
fn byref_array_element_writes_back_to_the_caller() {
    let vm = run("Sub AddInto(ByRef value As Integer)\n\
             value = value + 1\n\
             End Sub\n\
             Sub MySub()\n\
                 Dim values(1 To 2) As Integer\n\
                 values(1) = 5\n\
                 Call AddInto(values(1))\n\
                 result = values(1)\n\
             End Sub\n");
    assert_eq!(vm.variables["result"], Variant::Integer(6));
}

#[test]
fn byref_module_array_element_keeps_caller_scope_across_modules() {
    let modules = vec![
        module(
            "Caller",
            "Private values(1 To 1) As Integer\n\
                 Sub Main()\n\
                     values(1) = 4\n\
                     Call Increment(values(1))\n\
                     result = values(1)\n\
                 End Sub\n",
        ),
        module(
            "Callee",
            "Sub Increment(ByRef value As Integer)\n\
                 value = value + 1\n\
                 End Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Caller.Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn explicit_byref_expression_is_rejected_instead_of_becoming_byval() {
    let prog = parser::parse(
            "Sub AddInto(ByRef value As Integer)\n    value = value + 1\nEnd Sub\nSub MySub()\n    Call AddInto(5 + 1)\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    let error = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(
        error.contains("ByRef argument 1"),
        "unexpected error: {error}"
    );
    assert_eq!(
        vm.take_argument_failure(),
        Some(ArgumentFailure {
            procedure: "addinto".into(),
            parameter: Some("value".into()),
            position: 1,
            message: error,
        })
    );
}

#[test]
fn optional_sub_argument_uses_its_default_when_omitted() {
    let prog = parser::parse(
            "Sub Capture(Optional amount As Integer = 3)\n    Cells(1, 1).Value = amount\n    Cells(2, 1).Value = IsMissing(amount)\nEnd Sub\nSub MySub()\n    Call Capture()\nEnd Sub\n",
        )
        .unwrap();
    assert!(matches!(
        prog.subs[0].param_modes[0],
        ParamMode::OptionalByRef(Some(Expr::Integer(3)))
    ));
    assert!(matches!(
        prog.subs[1].body[0].stmt,
        Stmt::CallSub { ref name, ref args } if name == "capture" && args.is_empty()
    ));
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(2, 1), Variant::Boolean(true));
}

#[test]
fn paramarray_function_receives_the_remaining_values_as_an_array() {
    let vm = run(
        "Function CountItems(ParamArray items()) As Integer\n    CountItems = UBound(items) + 1\nEnd Function\nSub MySub()\n    result = CountItems(10, 20, 30)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(3));
}

#[test]
fn named_sub_arguments_are_bound_to_their_declared_positions() {
    let vm = run(
        "Sub Add(ByRef first As Integer, ByVal second As Integer)\n    first = first + second\nEnd Sub\nSub MySub()\n    total = 5\n    Call Add(second:=7, first:=total)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["total"], Variant::Integer(12));
}

#[test]
fn named_calls_preserve_missing_optional_parameters_in_the_middle() {
    let vm = run(
        "Sub Capture(Optional first As Integer = 3, Optional second As Integer = 4)\n    Cells(1, 1).Value = first + second\n    Cells(2, 1).Value = IsMissing(first)\n    Cells(3, 1).Value = IsMissing(second)\nEnd Sub\nSub MySub()\n    Call Capture(second:=9)\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(12));
    assert_eq!(vm.get_cell(2, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(3, 1), Variant::Boolean(false));
}

#[test]
fn named_function_calls_are_case_insensitive_and_preserve_optional_state() {
    let vm = run(
        "Function Capture(Optional first As Integer = 3, Optional second As Integer = 4) As Integer\n    Cells(1, 1).Value = IsMissing(first)\n    Capture = first + second\nEnd Function\nSub MySub()\n    result = Capture(SECOND:=9)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(12));
    assert_eq!(vm.get_cell(1, 1), Variant::Boolean(true));
}

#[test]
fn implicit_byref_scalar_variable_writes_back_without_rejecting_literals() {
    let vm = run(
        "Sub AddInto(value As Integer, amount As Integer)\n    value = value + amount\nEnd Sub\nSub MySub()\n    total = 5\n    Call AddInto(total, 7)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["total"], Variant::Integer(12));
}

#[test]
fn byref_record_field_writes_back_to_the_caller_record() {
    let vm = run(
        "Type Point\n    x As Integer\nEnd Type\nSub Shift(ByRef value As Integer)\n    value = value + 1\nEnd Sub\nSub MySub()\n    Dim point As Point\n    point.x = 4\n    Call Shift(point.x)\n    result = point.x\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn byref_nested_record_field_writes_back_through_the_full_path() {
    let vm = run(
        "Type Inner\n    value As Integer\nEnd Type\nType Outer\n    inner As Inner\nEnd Type\nSub Shift(ByRef value As Integer)\n    value = value + 2\nEnd Sub\nSub MySub()\n    Dim item As Outer\n    item.inner.value = 3\n    Call Shift(item.inner.value)\n    result = item.inner.value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn byref_record_array_field_writes_back_to_the_indexed_element() {
    let vm = run(
        "Type Point\n    x As Integer\nEnd Type\nSub Shift(ByRef value As Integer)\n    value = value + 1\nEnd Sub\nSub MySub()\n    Dim points(0) As Point\n    points(0).x = 6\n    Call Shift(points(0).x)\n    result = points(0).x\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(7));
}

#[test]
fn byref_module_record_field_preserves_module_scope() {
    let program = parser::parse(
            "Type Point\n    x As Integer\nEnd Type\nPublic point As Point\nSub Shift(ByRef value As Integer)\n    value = value + 3\nEnd Sub\nSub MySub()\n    point.x = 2\n    Call Shift(point.x)\n    result = point.x\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "mysub").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(5));
    assert_eq!(
        vm.vba
            .module_variables
            .get(&(None, "point".to_string()))
            .and_then(|value| match value {
                Variant::Record(fields) => fields.get("x"),
                _ => None,
            }),
        Some(&Variant::Integer(5))
    );
}

#[test]
fn byref_module_record_array_field_preserves_module_scope() {
    let program = parser::parse(
            "Type Point\n    x As Integer\nEnd Type\nPublic points(0) As Point\nSub Shift(ByRef value As Integer)\n    value = value + 4\nEnd Sub\nSub MySub()\n    points(0).x = 1\n    Call Shift(points(0).x)\n    result = points(0).x\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "mysub").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(5));
    assert!(matches!(
        vm.vba.module_variables.get(&(None, "points".to_string())),
        Some(Variant::VbaArray(array))
            if matches!(array.elements.first(), Some(Variant::Record(_)))
    ));
}

#[test]
fn declared_scalar_parameter_types_coerce_at_the_call_boundary() {
    let vm = run(
        "Sub Capture(number As Integer, text As String, flag As Boolean)\n    Cells(1, 1).Value = number\n    Cells(2, 1).Value = text\n    Cells(3, 1).Value = flag\nEnd Sub\nSub MySub()\n    Call Capture(3.8, 42, 1)\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
    assert_eq!(vm.get_cell(2, 1), Variant::Str("42".into()));
    assert_eq!(vm.get_cell(3, 1), Variant::Boolean(true));
}

#[test]
fn declared_integer_and_long_ranges_reject_overflow_at_the_call_boundary() {
    let cases = [
        (
            "Sub Capture(value As Integer)\nEnd Sub\nSub MySub()\n    Call Capture(32768)\nEnd Sub\n",
            "integer",
        ),
        (
            "Sub Capture(value As Long)\nEnd Sub\nSub MySub()\n    Call Capture(2147483648)\nEnd Sub\n",
            "long",
        ),
    ];
    for (source, type_name) in cases {
        let prog = parser::parse(source).unwrap();
        let mut vm = Vm::new();
        let error = vm.run_sub(&prog, "mysub").unwrap_err();
        assert!(
            error.contains(&format!("declared {type_name} range")),
            "unexpected error: {error}"
        );
    }
}

#[test]
fn typed_argument_coercion_failure_exposes_structured_argument_evidence() {
    let program = parser::parse(
        "Sub Capture(value As Integer)\nEnd Sub\nSub MySub()\n    Call Capture(32768)\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let error = vm.run_sub(&program, "mysub").unwrap_err();
    assert!(
        error.contains("declared integer range"),
        "unexpected error: {error}"
    );
    assert_eq!(
        vm.take_argument_failure(),
        Some(ArgumentFailure {
            procedure: "capture".into(),
            parameter: Some("value".into()),
            position: 1,
            message: error,
        })
    );
}

#[test]
fn declared_byref_writeback_reapplies_integer_coercion_to_array_elements() {
    let vm = run(
        "Sub Bump(ByRef value As Integer)\n    value = value + 0.6\nEnd Sub\nSub MySub()\n    Dim values(0) As Integer\n    values(0) = 1\n    Call Bump(values(0))\n    result = values(0)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Integer(2));
}

#[test]
fn declared_date_byref_writeback_preserves_date_variant() {
    let vm = run(
        "Sub SetDate(ByRef value As Date)\n    value = 45292\nEnd Sub\nSub MySub()\n    Dim value As Date\n    value = 0\n    Call SetDate(value)\n    result = TypeName(value)\n    serial = value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["result"], Variant::Str("Date".into()));
    assert_eq!(vm.variables["serial"], Variant::Date(45292));
}

#[test]
fn declared_currency_coercion_keeps_four_decimal_places() {
    let vm = run(
        "Sub Capture(value As Currency)\n    Cells(1, 1).Value = value\nEnd Sub\nSub MySub()\n    Call Capture(1.23456)\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Float(1.2346));
}

#[test]
fn currency_preserves_fixed_point_values_and_saves_numeric_cells() {
    let vm = run(r#"Sub MySub()
Dim money As Currency
before = TypeName(money) & ":" & CStr(money)
money = "1.23455"
other = CCur("0.0002")
total = money + other
mixed = money + CDbl(2)
product = money * 2
quotient = money / 2
negative = -money
absolute = Abs(negative)
subtype = VarType(money)
numeric = IsNumeric(money)
largest = CStr(CCur("922337203685477.5807"))
smallest = CStr(CCur("-922337203685477.5808"))
positive_tie = CCur("0.00005")
negative_tie = CCur("-0.00015")
Range("A1").Value2 = money
Range("A2").Formula = "=A1+1"
On Error Resume Next
other = CCur("922337203685477.5808")
overflow_code = Err.Number
End Sub"#);
    assert_eq!(vm.variables["before"], Variant::Str("Currency:0".into()));
    assert_eq!(vm.variables["total"], Variant::Currency(12_348));
    assert_eq!(vm.variables["mixed"], Variant::Currency(32_346));
    assert_eq!(vm.variables["product"], Variant::Currency(24_692));
    assert_eq!(vm.variables["quotient"], Variant::Float(0.6173));
    assert_eq!(vm.variables["negative"], Variant::Currency(-12_346));
    assert_eq!(vm.variables["absolute"], Variant::Currency(12_346));
    assert_eq!(vm.variables["subtype"], Variant::Integer(6));
    assert_eq!(vm.variables["numeric"], Variant::Boolean(true));
    assert_eq!(
        vm.variables["largest"],
        Variant::Str("922337203685477.5807".into())
    );
    assert_eq!(
        vm.variables["smallest"],
        Variant::Str("-922337203685477.5808".into())
    );
    assert_eq!(vm.variables["positive_tie"], Variant::Currency(0));
    assert_eq!(vm.variables["negative_tie"], Variant::Currency(-2));
    assert_eq!(vm.variables["overflow_code"], Variant::Integer(6));

    let file = std::env::temp_dir().join(format!("elixcee-currency-{}.xlsx", std::process::id()));
    let path = file.to_str().unwrap();
    crate::save_workbook(&vm, path).unwrap();
    let mut reloaded = Vm::new();
    let loaded = reloaded.load_workbook_file(path);
    std::fs::remove_file(file).unwrap();
    loaded.unwrap();
    assert_eq!(reloaded.get_cell(1, 1), Variant::Float(1.2346));
    assert_eq!(reloaded.get_cell(2, 1), Variant::Float(2.2346));
}

#[test]
fn declared_string_rejects_null_instead_of_coercing_to_empty() {
    let source =
        "Sub Capture(value As String)\nEnd Sub\nSub MySub()\n    Call Capture(Null)\nEnd Sub\n";
    let prog = parser::parse(source).unwrap();
    let mut vm = Vm::new();
    let error = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(
        error.contains("Invalid use of Null"),
        "unexpected error: {error}"
    );
}

// ── Phase 2C item 6: typed Function parameters and return type ───────────

#[test]
fn typed_function_params_and_return_type_parse_and_execute() {
    // `Function DoubleIt(x As Integer) As Integer` — previously failed
    // to parse ("expected newline, got Ident(\"as\")") at the return-
    // type annotation; typed params alone already worked.
    let prog = parser::parse(
            "Function DoubleIt(x As Integer) As Integer\n    DoubleIt = x * 2\nEnd Function\nSub MySub()\n    result = DoubleIt(21)\nEnd Sub\n",
        )
        .unwrap();
    assert_eq!(prog.funcs[0].params, vec!["x"]);
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(42));
}

#[test]
fn typed_function_multiple_params_and_double_return_type() {
    let vm = run(
        "Function Helper(x As Double, y As Double) As Double\n    Helper = x * x + y\nEnd Function\nSub MySub()\n    Range(\"A1\").Value = Helper(2, 3)\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Float(7.0));
}

// ── vb constants ─────────────────────────────────────────────────────────

#[test]
fn test_vb_string_constants() {
    let vm = run(
        "Sub MySub()\n    a = \"Hello\" & vbCrLf & \"World\"\n    b = \"tab\" & vbTab & \"here\"\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Str("Hello\r\nWorld".into()));
    assert_eq!(vm.variables["b"], Variant::Str("tab\there".into()));
}

// ── While ... Wend ───────────────────────────────────────────────────────

#[test]
fn test_while_wend() {
    let vm = run("Sub MySub()\n    x = 0\n    While x < 5\n        x = x + 1\n    Wend\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(5));
}

#[test]
fn test_while_wend_no_iteration() {
    let vm = run(
        "Sub MySub()\n    x = 10\n    While x < 5\n        x = x + 1\n    Wend\n    y = 99\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(10));
    assert_eq!(vm.variables["y"], Variant::Integer(99));
}

// ── Const ─────────────────────────────────────────────────────────────────

#[test]
fn test_const_declaration() {
    let vm = run("Sub MySub()\n    Const MAX_ROW As Long = 100\n    x = MAX_ROW\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(100));
}

#[test]
fn test_const_string() {
    let vm = run("Sub MySub()\n    Const PREFIX = \"ID_\"\n    s = PREFIX & \"001\"\nEnd Sub\n");
    assert_eq!(vm.variables["s"], Variant::Str("ID_001".into()));
}

// ── Empty / Null / Nothing ────────────────────────────────────────────────

#[test]
fn test_empty_literal() {
    // `Null` is no longer folded into `Empty` — they are genuinely
    // different VBA values (see `Variant::Null`), which is what makes
    // every documented Null-propagation rule expressible. `Nothing`
    // stays Empty: it's the null *object* reference, tracked in
    // `object_variables`, not a `Variant`.
    let vm = run("Sub MySub()\n    a = Empty\n    b = Null\n    c = Nothing\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Empty);
    assert_eq!(vm.variables["b"], Variant::Null);
    assert_eq!(vm.variables["c"], Variant::Empty);
}

// ── IIf ──────────────────────────────────────────────────────────────────

#[test]
fn test_iif_true() {
    let vm = run("Sub MySub()\n    x = IIf(1 > 0, \"yes\", \"no\")\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Str("yes".into()));
}

#[test]
fn test_iif_false() {
    let vm = run("Sub MySub()\n    x = IIf(0 > 1, 10, 20)\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(20));
}

// ── Format ───────────────────────────────────────────────────────────────

#[test]
fn test_format_decimal() {
    let vm = run("Sub MySub()\n    s = Format(3.14159, \"0.00\")\nEnd Sub\n");
    assert_eq!(vm.variables["s"], Variant::Str("3.14".into()));
}

#[test]
fn test_format_integer_no_dec() {
    let vm = run("Sub MySub()\n    s = Format(42, \"0\")\nEnd Sub\n");
    assert_eq!(vm.variables["s"], Variant::Str("42".into()));
}

#[test]
fn test_format_thousands_with_decimals_and_percent() {
    let vm = run(
        "Sub MySub()\n    a = Format(1234.5, \"#,##0.00\")\n    b = Format(0.125, \"0.0%\")\n    c = Format(-999.995, \"#,##0.00\")\n    d = Format(1234567, \"#,##0\")\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Str("1,234.50".into()));
    assert_eq!(vm.variables["b"], Variant::Str("12.5%".into()));
    assert_eq!(vm.variables["c"], Variant::Str("-1,000.00".into()));
    assert_eq!(vm.variables["d"], Variant::Str("1,234,567".into()));
}

// ── Builtins checked against Excel for Mac (compat/oracle-excel-mac) ────

#[test]
fn invalid_string_arguments_raise_error_5() {
    for call in [
        "Left(\"hello\", -1)",
        "Right(\"hello\", -1)",
        "Mid(\"hello\", 0)",
        "Mid(\"hello\", -1)",
        "InStr(0, \"hello\", \"l\")",
    ] {
        let err = run_err(&format!("Sub MySub()\n    x = {}\nEnd Sub\n", call));
        assert!(err.contains("Invalid procedure call"), "{call}: {err}");
    }
}

#[test]
fn zero_divided_by_zero_is_overflow() {
    let err = run_err("Sub MySub()\n    x = 0 / 0\nEnd Sub\n");
    assert!(err.contains("Overflow"), "{err}");
    let err = run_err("Sub MySub()\n    x = 5 / 0\nEnd Sub\n");
    assert!(err.contains("Division by zero"), "{err}");
}

#[test]
fn abs_of_null_is_null_and_string_plus_string_concatenates() {
    let vm = run("Sub MySub()\n    n = Null\n    a = Abs(n)\n    b = \"34\" + \"6\"\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Null);
    assert_eq!(vm.variables["b"], Variant::Str("346".into()));
}

#[test]
fn string_builtins_match_excel() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = InStrRev(\"hello\", \"l\")\n",
        "    b = Replace(\"aaaa\", \"a\", \"b\", 1, 2)\n",
        "    c = Replace(\"abcabc\", \"b\", \"X\", 3)\n",
        "    d = StrComp(\"a\", \"B\", vbTextCompare)\n",
        "    e = StrComp(\"a\", \"B\", vbBinaryCompare)\n",
        "    f = Space(3) & String(2, \"z\")\n",
        "    g = Hex(255) & \"/\" & Oct(8) & \"/\" & Hex(-1)\n",
        "    h = StrConv(\"hello world\", vbProperCase)\n",
        "    i = InStr(1, \"ABC\", \"b\", vbTextCompare)\n",
        "End Sub\n"
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(4));
    assert_eq!(vm.variables["b"], Variant::Str("bbaa".into()));
    assert_eq!(vm.variables["c"], Variant::Str("caXc".into()));
    assert_eq!(vm.variables["d"], Variant::Integer(-1));
    assert_eq!(vm.variables["e"], Variant::Integer(1));
    assert_eq!(vm.variables["f"], Variant::Str("   zz".into()));
    assert_eq!(vm.variables["g"], Variant::Str("FF/10/FFFF".into()));
    assert_eq!(vm.variables["h"], Variant::Str("Hello World".into()));
    assert_eq!(vm.variables["i"], Variant::Integer(2));
}

#[test]
fn like_operator_patterns() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = \"abc\" Like \"a*\"\n",
        "    b = \"a1c\" Like \"a#c\"\n",
        "    c = \"abc\" Like \"a[!b]c\"\n",
        "    d = \"F\" Like \"[A-Z]\"\n",
        "    e = \"ab\" Like \"a?\"\n",
        "End Sub\n"
    ));
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(true));
    assert_eq!(vm.variables["c"], Variant::Boolean(false));
    assert_eq!(vm.variables["d"], Variant::Boolean(true));
    assert_eq!(vm.variables["e"], Variant::Boolean(true));
}

#[test]
fn date_builtins_and_literals() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = DateSerial(2020, 1, 2)\n",
        "    b = #2020-01-02#\n",
        "    c = Year(#3/15/2021#) * 10000 + Month(#3/15/2021#) * 100 + Day(#3/15/2021#)\n",
        "    d = Weekday(DateSerial(2020, 1, 2))\n",
        "    e = DateDiff(\"d\", #1/1/2020#, #3/1/2020#)\n",
        "    f = DateAdd(\"m\", 1, #1/31/2020#)\n",
        "    g = Hour(TimeSerial(10, 30, 0)) * 100 + Minute(TimeSerial(10, 30, 0))\n",
        "    h = IsDate(\"2020-02-30\")\n",
        "    i = IsDate(\"2020-02-29\")\n",
        "End Sub\n"
    ));
    assert_eq!(vm.variables["a"], Variant::Date(43832));
    assert_eq!(vm.variables["b"], Variant::Date(43832));
    assert_eq!(vm.variables["c"], Variant::Integer(20210315));
    assert_eq!(vm.variables["d"], Variant::Integer(5));
    assert_eq!(vm.variables["e"], Variant::Integer(60));
    assert_eq!(vm.variables["f"], Variant::Date(43890));
    assert_eq!(vm.variables["g"], Variant::Integer(1030));
    assert_eq!(vm.variables["h"], Variant::Boolean(false));
    assert_eq!(vm.variables["i"], Variant::Boolean(true));
}

#[test]
fn ascw_and_chrw_use_utf16_code_units() {
    let vm = run(
        "Sub MySub()\n    a = AscW(\"\\\")\n    b = ChrW(12354)\n    c = AscW(ChrW(65))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(92));
    assert_eq!(vm.variables["b"], Variant::Str("\u{3042}".into()));
    assert_eq!(vm.variables["c"], Variant::Integer(65));
    let err = run_err("Sub MySub()\n    x = ChrW(70000)\nEnd Sub\n");
    assert!(err.contains("Invalid procedure call"), "{err}");
}

#[test]
fn cverr_maps_excel_error_numbers() {
    let vm = run("Sub MySub()\n    a = CVErr(2007)\n    b = CVErr(xlErrNA)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Error(ExcelError::DivZero));
    assert_eq!(vm.variables["b"], Variant::Error(ExcelError::NA));
}

// ── TypeName / VarType ───────────────────────────────────────────────────

#[test]
fn test_typename() {
    let vm = run(
        "Sub MySub()\n    a = TypeName(42)\n    b = TypeName(\"hi\")\n    c = TypeName(True)\n    d = TypeName(Empty)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Str("Long".into()));
    assert_eq!(vm.variables["b"], Variant::Str("String".into()));
    assert_eq!(vm.variables["c"], Variant::Str("Boolean".into()));
    assert_eq!(vm.variables["d"], Variant::Str("Empty".into()));
}

// ── Arrays ───────────────────────────────────────────────────────────────

#[test]
fn test_dim_array_write_read() {
    let vm = run(
        "Sub MySub()\n    Dim arr(5)\n    arr(0) = 10\n    arr(3) = 99\n    a = arr(0)\n    b = arr(3)\n    c = arr(1)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(10));
    assert_eq!(vm.variables["b"], Variant::Integer(99));
    assert_eq!(vm.variables["c"], Variant::Empty);
}

#[test]
fn test_dim_array_loop() {
    let vm = run(
        "Sub MySub()\n    Dim arr(4)\n    For i = 0 To 4\n        arr(i) = i * 2\n    Next i\n    s = 0\n    For i = 0 To 4\n        s = s + arr(i)\n    Next i\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Integer(20)); // 0+2+4+6+8
}

#[test]
fn test_redim_preserve() {
    let vm = run(
        "Sub MySub()\n    Dim arr(2)\n    arr(0) = 1\n    arr(1) = 2\n    ReDim Preserve arr(4)\n    arr(3) = 99\n    a = arr(0)\n    b = arr(3)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(99));
}

#[test]
fn test_ubound_lbound() {
    let vm =
        run("Sub MySub()\n    Dim arr(9)\n    u = UBound(arr)\n    l = LBound(arr)\nEnd Sub\n");
    assert_eq!(vm.variables["u"], Variant::Integer(9));
    assert_eq!(vm.variables["l"], Variant::Integer(0));
}

#[test]
fn dim_array_explicit_lower_bound_is_honored() {
    let vm = run(
        "Sub MySub()\n    Dim arr(2 To 8)\n    l = LBound(arr)\n    u = UBound(arr)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["l"], Variant::Integer(2));
    assert_eq!(vm.variables["u"], Variant::Integer(8));
}

#[test]
fn dim_array_explicit_lower_bound_indices_read_and_write_at_their_real_positions() {
    let vm = run(
        "Sub MySub()\n    Dim arr(2 To 4)\n    arr(2) = 10\n    arr(4) = 30\n    a = arr(2)\n    b = arr(4)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(10));
    assert_eq!(vm.variables["b"], Variant::Integer(30));
}

#[test]
fn dim_array_index_below_an_explicit_lower_bound_is_out_of_range() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(2 To 4)\n    arr(1) = 1\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn option_base_one_shifts_the_default_lower_bound() {
    let vm = run(
        "Option Base 1\nSub MySub()\n    Dim arr(5)\n    l = LBound(arr)\n    u = UBound(arr)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["l"], Variant::Integer(1));
    assert_eq!(vm.variables["u"], Variant::Integer(5));
}

#[test]
fn option_base_one_does_not_override_an_explicit_lower_bound() {
    let vm = run("Option Base 1\nSub MySub()\n    Dim arr(0 To 5)\n    l = LBound(arr)\nEnd Sub\n");
    assert_eq!(vm.variables["l"], Variant::Integer(0));
}

#[test]
fn dim_array_empty_parens_declares_a_dynamic_array_sizable_by_redim() {
    let vm = run(
        "Sub MySub()\n    Dim arr()\n    ReDim arr(5)\n    arr(3) = 99\n    u = UBound(arr)\n    v = arr(3)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["u"], Variant::Integer(5));
    assert_eq!(vm.variables["v"], Variant::Integer(99));
}

#[test]
fn erase_on_a_fixed_array_resets_elements_to_empty_but_keeps_its_bounds() {
    let vm = run(
        "Sub MySub()\n    Dim arr(3)\n    arr(0) = 5\n    arr(1) = 10\n    Erase arr\n    e = IsEmpty(arr(0))\n    u = UBound(arr)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["e"], Variant::Boolean(true));
    assert_eq!(vm.variables["u"], Variant::Integer(3));
}

#[test]
fn erase_on_an_explicit_lower_bound_array_preserves_that_bound_too() {
    let vm = run(
        "Sub MySub()\n    Dim arr(2 To 4)\n    arr(2) = 5\n    Erase arr\n    l = LBound(arr)\n    e = IsEmpty(arr(2))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["l"], Variant::Integer(2));
    assert_eq!(vm.variables["e"], Variant::Boolean(true));
}

#[test]
fn test_split_join() {
    let vm = run(
        "Sub MySub()\n    arr = Split(\"a,b,c\", \",\")\n    s = Join(arr, \"-\")\n    n = UBound(arr)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Str("a-b-c".into()));
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

#[test]
fn test_isarray() {
    let vm =
        run("Sub MySub()\n    Dim arr(3)\n    a = IsArray(arr)\n    b = IsArray(42)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(false));
}

// ── Multi-dimensional VBA arrays ────────────────────────────────────

#[test]
fn two_dimensional_array_second_index_selects_a_genuinely_distinct_element() {
    // The bug this phase fixes: elixcee's array storage used to be
    // genuinely 1-D, so `arr(2,0)` and `arr(2,1)` silently collapsed
    // onto the same internal slot.
    let vm = run(
        "Sub MySub()\n    Dim arr(3, 2)\n    arr(2, 0) = 111\n    arr(2, 1) = 222\n\
             a = arr(2, 0)\n    b = arr(2, 1)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(111));
    assert_eq!(vm.variables["b"], Variant::Integer(222));
}

#[test]
fn lbound_ubound_report_each_dimension_of_a_two_dimensional_array_independently() {
    let vm = run("Sub MySub()\n    Dim arr(1 To 3, -2 To 2)\n\
             a = LBound(arr, 1)\n    b = UBound(arr, 1)\n\
             c = LBound(arr, 2)\n    d = UBound(arr, 2)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(3));
    assert_eq!(vm.variables["c"], Variant::Integer(-2));
    assert_eq!(vm.variables["d"], Variant::Integer(2));
}

#[test]
fn ubound_dimension_zero_is_subscript_out_of_range() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    u = UBound(arr, 0)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn ubound_of_a_dimension_beyond_the_arrays_rank_is_subscript_out_of_range() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    u = UBound(arr, 3)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn too_few_subscripts_on_a_two_dimensional_array_is_not_silently_accepted() {
    let prog = parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    a = arr(1)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn too_many_subscripts_on_a_two_dimensional_array_is_not_silently_accepted() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    a = arr(1, 1, 1)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn array_out_of_bounds_evidence_on_a_two_dimensional_array_reports_the_failing_dimensions_own_bounds()
 {
    // Regression for a zip/enumerate mixup: the evidence must name
    // dimension 2's bounds (0..2), not dimension 1's (0..3), since
    // dimension 2's index (-1) is the one that's actually out of range.
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    arr(0, -1) = 1\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::ArrayIndexOutOfBounds {
            name,
            index,
            lower,
            upper,
        }) => {
            assert_eq!(name, "arr");
            assert_eq!(index, -1);
            assert_eq!(lower, 0);
            assert_eq!(upper, 2);
        }
        other => panic!("expected ArrayIndexOutOfBounds, got {:?}", other),
    }
}

#[test]
fn an_out_of_range_index_on_either_dimension_of_a_two_dimensional_array_errors() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    arr(4, 0) = 1\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");

    let prog2 =
        parser::parse("Sub MySub()\n    Dim arr(3, 2)\n    arr(0, -1) = 1\nEnd Sub\n").unwrap();
    let mut vm2 = Vm::new();
    let err2 = vm2.run_sub(&prog2, "mysub").unwrap_err();
    assert_eq!(err2, "Subscript out of range");
}

#[test]
fn option_base_one_shifts_every_dimensions_default_lower_bound() {
    let vm = run("Option Base 1\nSub MySub()\n    Dim arr(3, 2)\n\
             a = LBound(arr, 1)\n    b = LBound(arr, 2)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(1));
}

#[test]
fn strict_resolution_enforces_option_explicit_before_execution() {
    let prog = parser::parse(
        "Option Explicit\nSub MySub()\n    Dim total As Long\n    total = missing + 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.strict_resolution = true;
    let error = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(error.contains("missing"), "unexpected error: {error}");
    assert!(!vm.variables.contains_key("total"));
}

#[test]
fn option_compare_controls_vba_string_operators() {
    let binary = parser::parse(
            "Option Compare Binary\nSub Main()\n    equal = \"A\" = \"a\"\n    before = \"A\" < \"a\"\nEnd Sub\n",
        )
        .unwrap();
    let mut binary_vm = Vm::new();
    binary_vm.run_sub(&binary, "main").unwrap();
    assert_eq!(
        binary_vm.variables.get("equal"),
        Some(&Variant::Boolean(false))
    );
    assert_eq!(
        binary_vm.variables.get("before"),
        Some(&Variant::Boolean(true))
    );

    let text = parser::parse(
            "Option Compare Text\nSub Main()\n    equal = \"A\" = \"a\"\n    before = \"A\" < \"a\"\nEnd Sub\n",
        )
        .unwrap();
    let mut text_vm = Vm::new();
    text_vm.run_sub(&text, "main").unwrap();
    assert_eq!(
        text_vm.variables.get("equal"),
        Some(&Variant::Boolean(true))
    );
    assert_eq!(
        text_vm.variables.get("before"),
        Some(&Variant::Boolean(false))
    );
}

#[test]
fn option_compare_applies_to_select_case_matching() {
    let program = parser::parse(
            "Option Compare Binary\nSub Main()\n    Select Case \"A\"\n    Case \"a\"\n        result = 1\n    Case \"A\"\n        result = 2\n    End Select\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "main").unwrap();
    assert_eq!(vm.variables.get("result"), Some(&Variant::Integer(2)));
}

#[test]
fn module_variable_is_shared_by_procedures_and_survives_repeated_runs() {
    let program = parser::parse(
            "Private counter As Long\nSub Increment()\n    counter = counter + 1\nEnd Sub\nSub Main()\n    Call Increment\n    Call Increment\n    Cells(1, 1).Value = counter\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    vm.run_sub(&program, "increment").unwrap();
    vm.run_sub(&program, "main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(5));
}

#[test]
fn module_array_supports_bounds_read_write_and_redim_preserve() {
    let program = parser::parse(
            "Private values(1 To 3) As Long\nSub Main()\n    values(2) = 7\n    ReDim Preserve values(1 To 5)\n    Cells(1, 1).Value = values(2)\n    Cells(1, 2).Value = UBound(values)\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(5));
}

#[test]
fn dynamic_module_array_can_be_redimensioned() {
    let program = parser::parse(
            "Private values() As Long\nSub Main()\n    ReDim values(1 To 2)\n    values(2) = 9\n    Cells(1, 1).Value = values(2)\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(9));
}

#[test]
fn three_dimensional_array_reads_and_writes_at_their_real_positions() {
    let vm = run(
        "Sub MySub()\n    Dim arr(1, 1, 1)\n    arr(0, 0, 0) = 1\n    arr(1, 1, 1) = 8\n\
             a = arr(0, 0, 0)\n    b = arr(1, 1, 1)\n    c = arr(0, 1, 0)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(8));
    // Never written — real VBA's default Empty, not a collision with
    // one of the two writes above.
    assert_eq!(vm.variables["c"], Variant::Empty);
}

#[test]
fn redim_preserve_on_a_two_dimensional_array_keeps_every_element_at_its_own_subscript() {
    let vm = run(
        "Sub MySub()\n    Dim arr(1, 1)\n    arr(0, 0) = 1\n    arr(0, 1) = 2\n\
             arr(1, 0) = 3\n    arr(1, 1) = 4\n    ReDim Preserve arr(1, 3)\n\
             a = arr(0, 0)\n    b = arr(1, 1)\n    c = arr(1, 3)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(4));
    assert_eq!(vm.variables["c"], Variant::Empty);
}

#[test]
fn redim_preserve_changing_a_non_last_dimension_of_a_two_dimensional_array_errors() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(1, 1)\n    ReDim Preserve arr(3, 1)\nEnd Sub\n")
            .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn redim_preserve_changing_the_last_dimensions_lower_bound_errors_even_at_rank_1() {
    // Real VBA's `Preserve` only grows/shrinks the last dimension's
    // *upper* bound — its lower bound (and every other dimension's
    // bounds entirely) must stay exactly what they were, or an
    // existing element has no well-defined subscript to land at.
    let prog = parser::parse(
        "Sub MySub()\n    Dim arr(0 To 5)\n    ReDim Preserve arr(2 To 8)\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn erase_on_a_two_dimensional_array_resets_elements_but_keeps_every_dimensions_bounds() {
    let vm = run(
        "Sub MySub()\n    Dim arr(1 To 2, 1 To 2)\n    arr(1, 1) = 9\n    Erase arr\n\
             e = IsEmpty(arr(1, 1))\n    l1 = LBound(arr, 1)\n    l2 = LBound(arr, 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["e"], Variant::Boolean(true));
    assert_eq!(vm.variables["l1"], Variant::Integer(1));
    assert_eq!(vm.variables["l2"], Variant::Integer(1));
}

#[test]
fn a_dynamic_array_before_its_first_redim_errors_on_any_subscript_access() {
    let prog = parser::parse("Sub MySub()\n    Dim arr()\n    a = arr(0)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
}

#[test]
fn an_absurdly_huge_two_dimensional_dim_is_rejected_as_out_of_memory_not_a_hang_or_crash() {
    let prog =
        parser::parse("Sub MySub()\n    Dim arr(2000000000, 2000000000)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Out of memory");
}

#[test]
fn a_dimension_product_that_overflows_i64_is_also_rejected_as_out_of_memory() {
    let prog = parser::parse(&format!(
        "Sub MySub()\n    Dim arr({}, {})\nEnd Sub\n",
        i64::MAX / 2,
        i64::MAX / 2
    ))
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Out of memory");
}

#[test]
fn array_function_and_split_still_produce_a_plain_one_dimensional_zero_based_array() {
    // Regression: `Array()`/`Split()` migrated to `Variant::VbaArray`
    // alongside real `Dim` arrays — this pins their externally
    // observable shape (0-based, rank 1) stays exactly what it was.
    let vm = run(
        "Sub MySub()\n    a = Array(10, 20, 30)\n    l = LBound(a)\n    u = UBound(a)\n\
             v = a(1)\n    s = Split(\"x,y\", \",\")\n    su = UBound(s)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["l"], Variant::Integer(0));
    assert_eq!(vm.variables["u"], Variant::Integer(2));
    assert_eq!(vm.variables["v"], Variant::Integer(20));
    assert_eq!(vm.variables["su"], Variant::Integer(1));
}

#[test]
fn a_two_dimensional_array_assigned_to_another_variable_keeps_its_shape() {
    let vm = run(
        "Sub MySub()\n    Dim arr(1, 1)\n    arr(1, 1) = 42\n    other = arr\n\
             v = other(1, 1)\n    u = UBound(other, 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["v"], Variant::Integer(42));
    assert_eq!(vm.variables["u"], Variant::Integer(1));
}

#[test]
fn a_two_dimensional_array_passed_to_a_function_and_returned_keeps_its_shape() {
    let vm = run("Function Echo(a)\n    Echo = a\nEnd Function\n\
             Sub MySub()\n    Dim arr(1, 1)\n    arr(0, 1) = 7\n    r = Echo(arr)\n\
             v = r(0, 1)\n    u2 = UBound(r, 2)\nEnd Sub\n");
    assert_eq!(vm.variables["v"], Variant::Integer(7));
    assert_eq!(vm.variables["u2"], Variant::Integer(1));
}

#[test]
fn test_isnumeric_accepts_numeric_strings_not_just_numeric_variants() {
    // Used to only check the Variant's own type (Integer/Float),
    // missing real VBA's IsNumeric("123") == True entirely.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = IsNumeric(\"123\")\n",
        "    b = IsNumeric(\"12.5\")\n",
        "    c = IsNumeric(\" 42 \")\n",
        "    d = IsNumeric(\"abc\")\n",
        "    e = IsNumeric(\"12abc\")\n",
        "    f = IsNumeric(123)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(true));
    assert_eq!(vm.variables["c"], Variant::Boolean(true));
    assert_eq!(vm.variables["d"], Variant::Boolean(false));
    assert_eq!(vm.variables["e"], Variant::Boolean(false));
    assert_eq!(vm.variables["f"], Variant::Boolean(true));
}

#[test]
fn test_vba_val_parses_leading_numeric_prefix() {
    // Real VBA's Val() parses a leading numeric prefix and stops at
    // the first character that doesn't fit -- Val("123abc") is 123,
    // not 0. Used to require the entire string to parse as f64, so
    // any trailing non-numeric character silently zeroed the result.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = Val(\"123abc\")\n",
        "    b = Val(\"  42.5xyz\")\n",
        "    c = Val(\"abc\")\n",
        "    d = Val(\"\")\n",
        "    e = Val(\"-5.5xyz\")\n",
        "    f = Val(\".5\")\n",
        "    g = Val(\"5.\")\n",
        "    h = Val(\"5\")\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(123));
    assert_eq!(vm.variables["b"], Variant::Float(42.5));
    assert_eq!(vm.variables["c"], Variant::Integer(0));
    assert_eq!(vm.variables["d"], Variant::Integer(0));
    assert_eq!(vm.variables["e"], Variant::Float(-5.5));
    assert_eq!(vm.variables["f"], Variant::Float(0.5));
    assert_eq!(vm.variables["g"], Variant::Integer(5));
    assert_eq!(vm.variables["h"], Variant::Integer(5));
}

// ── Application properties ────────────────────────────────────────────────

#[test]
fn test_app_prop_noop() {
    let vm = run(
        "Sub MySub()\n    Application.ScreenUpdating = False\n    Application.EnableEvents = False\n    x = 1\n    Application.ScreenUpdating = True\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(1));
}

#[test]
fn explicit_event_dispatch_honors_enable_events_and_reentry_guard() {
    let program =
        parser::parse("Sub Workbook_Open()\n    Cells(1,1).Value = 7\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    assert!(vm.enable_events());
    assert!(vm.run_event(&program, "workbook_open").unwrap());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));

    vm.set_enable_events(false);
    assert!(!vm.run_event(&program, "Workbook_Open").unwrap());
    vm.set_enable_events(true);
    vm.vba.event_dispatch_depth = 1;
    assert!(!vm.run_event(&program, "Workbook_Open").unwrap());
}

#[test]
fn explicit_event_dispatch_rejects_target_bound_handlers() {
    let program =
        parser::parse("Sub Worksheet_Change(Target As Range)\n    Cells(1,1).Value = 7\nEnd Sub\n")
            .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_event(&program, "Worksheet_Change").unwrap_err();
    assert!(err.contains("Target binding is not implemented"), "{err:?}");
}

#[test]
fn run_sub_with_events_auto_dispatches_change_after_vba_cell_write() {
    let program = parser::parse(
            "Sub Main()\n    Cells(1,1).Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Value = 7 Then\n        Cells(1,2).Value = 8\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
}

#[test]
fn run_sub_with_events_dispatches_the_full_range_for_range_writes() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"A1:B1\").Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Columns.Count = 2 Then\n        Cells(1,3).Value = Target.Columns.Count\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(2));
}

#[test]
fn worksheet_change_target_exposes_address_row_and_column() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"C4:D5\").Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Address = \"$C$4:$D$5\" Then\n        Cells(1,1).Value = Target.Row\n        Cells(1,2).Value = Target.Column\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(3));
}

#[test]
fn worksheet_change_target_cells_count_matches_rectangle_dimensions() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"C4:D5\").Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Cells.Count = 4 Then Cells(1,1).Value = 1\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

#[test]
fn worksheet_change_target_parent_name_identifies_its_bound_sheet() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"A1\").Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Parent.Name = \"Sheet1\" Then\n        Application.EnableEvents = False\n        Cells(1,1).Value = 1\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

#[test]
fn run_sub_with_events_auto_dispatches_after_formula_write() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"A1\").Formula = \"=1+1\"\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Value = 2 Then\n        Cells(1,2).Value = 3\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(3));
}

#[test]
fn run_sub_with_events_dispatches_one_full_target_for_formula_range_write() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"A1:B1\").Formula = \"=1+1\"\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Columns.Count = 2 Then\n        Cells(1,3).Value = Target.Columns.Count\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(2));
}

#[test]
fn explicit_event_dispatch_rejects_duplicate_handlers_in_one_program() {
    let program =
        parser::parse("Sub Workbook_Open()\nEnd Sub\nSub Workbook_Open()\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_event(&program, "Workbook_Open").unwrap_err();
    assert!(err.contains("dispatch order is ambiguous"), "{err:?}");
}

#[test]
fn worksheet_change_binds_explicit_target_range() {
    let program =
        parser::parse("Sub Worksheet_Change(Target As Range)\n    Target.Value = 11\nEnd Sub\n")
            .unwrap();
    let mut vm = Vm::new();
    assert!(vm.run_worksheet_change(&program, "B2").unwrap());
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(11));
}

#[test]
fn worksheet_change_rejects_invalid_explicit_target_range() {
    let program = parser::parse("Sub Worksheet_Change(Target As Range)\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_worksheet_change(&program, "B0").unwrap_err();
    assert!(err.contains("invalid target range"), "{err:?}");
}

#[test]
fn opt_in_workbook_open_runs_before_main_entrypoint() {
    let program = parser::parse(
        "Sub Workbook_Open()\n    Cells(1,1).Value = 7\nEnd Sub\n\
             Sub Main()\n    Cells(1,2).Value = Cells(1,1).Value + 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
}

#[test]
fn opt_in_workbook_open_failure_stops_main_entrypoint() {
    let program = parser::parse(
        "Sub Workbook_Open()\n    Err.Raise 5\nEnd Sub\n\
             Sub Main()\n    Cells(1,1).Value = 99\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    assert!(vm.run_sub_with_events(&program, "Main").is_err());
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
}

#[test]
fn test_xl_constants() {
    let vm =
        run("Sub MySub()\n    a = xlUp\n    b = xlDown\n    c = xlCalculationManual\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(-4162));
    assert_eq!(vm.variables["b"], Variant::Integer(-4121));
    assert_eq!(vm.variables["c"], Variant::Integer(-4135));
}

// ── Range write / copy / read ─────────────────────────────────────────────

#[test]
fn test_range_write_value() {
    let vm = run(
        "Sub MySub()\n    Range(\"A1\").Value = 42\n    Range(\"B2\").Value = \"hello\"\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
    assert_eq!(vm.get_cell(2, 2), Variant::Str("hello".into()));
}

#[test]
fn test_range_write_formula() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(1,2).Value = 20\n    Range(\"C1\").Formula = \"=SUM(A1:B1)\"\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(30));
}

#[test]
fn formula_rect_read_distinguishes_formula_from_calculated_value_and_replacement() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=1+1").unwrap();
    assert_eq!(
        vm.read_formula_rect("sheet1", 1, 1, 1, 2),
        vec![vec![Some("=1+1".to_string()), None]]
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[vec![Variant::Integer(9), Variant::Empty]],
    );
    assert_eq!(
        vm.read_formula_rect("sheet1", 1, 1, 1, 2),
        vec![vec![None, None]]
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(9));
}

#[test]
fn test_range_copy() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = 20\n    Cells(3,1).Value = 30\n    Range(\"A1:A3\").Copy Destination:=Range(\"B1\")\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(20));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(30));
}

#[test]
fn test_range_read_expr() {
    let vm = run("Sub MySub()\n    Cells(5,1).Value = 99\n    x = Range(\"A5\").Value\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(99));
}

// ── WorksheetFunction ────────────────────────────────────────────────────

#[test]
fn test_wsf_sum() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = 20\n    Cells(3,1).Value = 30\n    s = WorksheetFunction.Sum(Range(\"A1:A3\"))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Integer(60));
}

#[test]
fn test_wsf_max_min() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 5\n    Cells(2,1).Value = 3\n    Cells(3,1).Value = 8\n    mx = WorksheetFunction.Max(Range(\"A1:A3\"))\n    mn = WorksheetFunction.Min(Range(\"A1:A3\"))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["mx"], Variant::Integer(8));
    assert_eq!(vm.variables["mn"], Variant::Integer(3));
}

#[test]
fn test_wsf_average() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = 20\n    av = WorksheetFunction.Average(Range(\"A1:A2\"))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["av"], Variant::Integer(15));
}

#[test]
fn test_wsf_countif() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 5\n    Cells(2,1).Value = 10\n    Cells(3,1).Value = 3\n    n = WorksheetFunction.CountIf(Range(\"A1:A3\"), \">4\")\nEnd Sub\n",
    );
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

#[test]
fn test_wsf_sumif() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 5\n    Cells(2,1).Value = 10\n    Cells(3,1).Value = 3\n    s = WorksheetFunction.SumIf(Range(\"A1:A3\"), \">4\")\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Integer(15));
}

#[test]
fn test_wsf_application_prefix() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 7\n    Cells(2,1).Value = 3\n    s = Application.WorksheetFunction.Sum(Range(\"A1:A2\"))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Integer(10));
}

#[test]
fn test_wsf_match() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"a\"\n    Cells(2,1).Value = \"b\"\n    Cells(3,1).Value = \"c\"\n    pos = WorksheetFunction.Match(\"b\", Range(\"A1:A3\"), 0)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["pos"], Variant::Integer(2));
}

#[test]
fn test_wsf_textjoin_flattens_ranges_and_skips_empty_values() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"A\"\n    Cells(2,1).Value = \"\"\n    Cells(3,1).Value = \"C\"\n    s = WorksheetFunction.TextJoin(\",\", True, Range(\"A1:A3\"))\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Str("A,C".into()));
}

#[test]
fn test_wsf_xlookup_exact_and_reverse_search() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"A\"\n    Cells(2,1).Value = \"B\"\n    Cells(3,1).Value = \"B\"\n    Cells(1,2).Value = 10\n    Cells(2,2).Value = 20\n    Cells(3,2).Value = 30\n    first = WorksheetFunction.XLookup(\"B\", Range(\"A1:A3\"), Range(\"B1:B3\"))\n    last = WorksheetFunction.XLookup(\"B\", Range(\"A1:A3\"), Range(\"B1:B3\"), -1, 0, -1)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["first"], Variant::Integer(20));
    assert_eq!(vm.variables["last"], Variant::Integer(30));
}

#[test]
fn test_wsf_xlookup_wildcard_and_binary_search() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"alpha\"\n    Cells(2,1).Value = \"beta\"\n    Cells(3,1).Value = \"gamma\"\n    Cells(1,2).Value = 10\n    Cells(2,2).Value = 20\n    Cells(3,2).Value = 30\n    wildcard = WorksheetFunction.XLookup(\"b*\", Range(\"A1:A3\"), Range(\"B1:B3\"), \"NF\", 2)\n    binary = WorksheetFunction.XLookup(20, Range(\"B1:B3\"), Range(\"A1:A3\"), \"NF\", 0, 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["wildcard"], Variant::Integer(20));
    assert_eq!(vm.variables["binary"], Variant::Str("beta".into()));
}

#[test]
fn test_wsf_xmatch_exact_and_reverse_search() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"A\"\n    Cells(2,1).Value = \"B\"\n    Cells(3,1).Value = \"B\"\n    first = WorksheetFunction.XMatch(\"B\", Range(\"A1:A3\"))\n    last = WorksheetFunction.XMatch(\"B\", Range(\"A1:A3\"), 0, -1)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["first"], Variant::Integer(2));
    assert_eq!(vm.variables["last"], Variant::Integer(3));
}

#[test]
fn test_wsf_xmatch_wildcard_and_binary_search() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"alpha\"\n    Cells(2,1).Value = \"beta\"\n    Cells(3,1).Value = \"gamma\"\n    Cells(1,2).Value = 10\n    Cells(2,2).Value = 20\n    Cells(3,2).Value = 30\n    wildcard = WorksheetFunction.XMatch(\"g*\", Range(\"A1:A3\"), 2)\n    binary = WorksheetFunction.XMatch(20, Range(\"B1:B3\"), 0, 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["wildcard"], Variant::Integer(3));
    assert_eq!(vm.variables["binary"], Variant::Integer(2));
}

// ── Range("A1:A10").Value 多セル読み取り ─────────────────────────────────

#[test]
fn test_range_read_multi_cell() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Cells(3,1).Value = 3\n    x = Range(\"A1:A3\").Value\nEnd Sub\n",
    );
    assert_eq!(
        vm.variables["x"],
        range_value_array(
            3,
            1,
            vec![
                Variant::Integer(1),
                Variant::Integer(2),
                Variant::Integer(3)
            ]
        )
    );
}

#[test]
fn test_range_read_single_cell_backward_compat() {
    let vm = run("Sub MySub()\n    Cells(5,1).Value = 99\n    x = Range(\"A5\").Value\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(99));
}

#[test]
fn test_range_read_2d_row_major() {
    // A1=1, B1=2, A2=3, B2=4 → Range("A1:B2").Value is a (1 To 2, 1 To 2) array
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,2).Value = 2\n    Cells(2,1).Value = 3\n    Cells(2,2).Value = 4\n    arr = Range(\"A1:B2\").Value\n    a = arr(1, 1)\n    b = arr(1, 2)\n    c = arr(2, 1)\n    d = arr(2, 2)\n    e = LBound(arr, 1) & UBound(arr, 1) & LBound(arr, 2) & UBound(arr, 2)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["e"], Variant::Str("1212".into()));
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert_eq!(vm.variables["c"], Variant::Integer(3));
    assert_eq!(vm.variables["d"], Variant::Integer(4));
}

// ── Cells.Find ───────────────────────────────────────────────────────────

#[test]
fn test_cells_find_row() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"apple\"\n    Cells(2,1).Value = \"banana\"\n    Cells(3,1).Value = \"cherry\"\n    r = Cells.Find(What:=\"banana\").Row\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(2));
}

#[test]
fn test_cells_find_column() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"x\"\n    Cells(1,2).Value = \"y\"\n    Cells(1,3).Value = \"z\"\n    c = Cells.Find(What:=\"y\").Column\nEnd Sub\n",
    );
    assert_eq!(vm.variables["c"], Variant::Integer(2));
}

#[test]
fn test_cells_find_not_found() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"a\"\n    r = Cells.Find(What:=\"missing\").Row\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(0));
}

#[test]
fn test_cells_find_extra_kwargs() {
    let vm = run(
        "Sub MySub()\n    Cells(2,1).Value = 42\n    r = Cells.Find(What:=42, LookIn:=xlValues, SearchDirection:=xlPrevious).Row\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r"], Variant::Integer(2));
}

#[test]
fn test_cells_find_match_case_is_explicit_and_defaults_to_false() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"Alpha\"\n    insensitive = Cells.Find(What:=\"alpha\").Row\n    sensitive = Cells.Find(What:=\"alpha\", MatchCase:=True).Row\nEnd Sub\n",
    );
    assert_eq!(vm.variables["insensitive"], Variant::Integer(1));
    assert_eq!(vm.variables["sensitive"], Variant::Integer(0));
}

// ── EntireRow / EntireColumn ──────────────────────────────────────────────

#[test]
fn test_entirerow_delete() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Cells(3,1).Value = 3\n    Range(\"A2:A2\").EntireRow.Delete\n    x = Cells(2,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(3)); // 3 が行2に移動
}

#[test]
fn test_entirerow_clear() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 99\n    Range(\"A1\").EntireRow.Clear\n    x = Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Empty);
}

#[test]
fn test_entirerow_clear_contents() {
    let vm = run(
        "Sub MySub()\n    Cells(2,1).Value = 55\n    Range(\"A2\").EntireRow.ClearContents\n    x = Cells(2,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Empty);
}

#[test]
fn test_entirecolumn_delete() {
    // GitHub #8: EntireColumn.Delete used to delete the ROW the reference cell was
    // in (RangeDelete ignored which axis EntireRow/EntireColumn meant) -- column B
    // must be removed here, column A and C's former contents (now shifted into B)
    // must survive, and row 1 (which B1 is in) must NOT be the thing that vanishes.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(1,2).Value = 20\n    Cells(1,3).Value = 30\n    Range(\"B1\").EntireColumn.Delete\n    a = Cells(1,1).Value\n    b = Cells(1,2).Value\n    c = Cells(1,3).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(10)); // column A untouched
    assert_eq!(vm.variables["b"], Variant::Integer(30)); // column C shifted into B
    assert_eq!(vm.variables["c"], Variant::Empty); // nothing shifted into C
}

// Rows(n)/Columns(n) chained with their own Entire* qualifier, string specs,
// whole-line Range addresses and sheet-qualified forms: each used to be a
// silent no-op (Unsupported) or a hard error -- follow-up to GitHub #7/#8.
fn rows_abc() -> &'static str {
    "    Cells(1,1).Value = \"a\"\n    Cells(2,1).Value = \"b\"\n    Cells(3,1).Value = \"c\"\n    Cells(4,1).Value = \"d\"\n    Cells(1,2).Value = 1\n    Cells(1,3).Value = 2\n    Cells(1,4).Value = 3\n"
}

fn col_a_and_row_1(vm: &Vm) -> (Vec<Option<String>>, Vec<Option<String>>) {
    let cells = vm.cells();
    let s = |r: u32, c: u32| cells.get(&(r, c)).map(|v| format!("{:?}", v));
    (
        (1..=4).map(|r| s(r, 1)).collect(),
        (1..=4).map(|c| s(1, c)).collect(),
    )
}

fn assert_same_effect(a: &str, b: &str) {
    let va = run(&format!("Sub MySub()\n{}    {}\nEnd Sub\n", rows_abc(), a));
    let vb = run(&format!("Sub MySub()\n{}    {}\nEnd Sub\n", rows_abc(), b));
    let base = run(&format!("Sub MySub()\n{}End Sub\n", rows_abc()));
    assert_ne!(
        col_a_and_row_1(&vb),
        col_a_and_row_1(&base),
        "`{}` must change something",
        b
    );
    assert_eq!(
        col_a_and_row_1(&va),
        col_a_and_row_1(&vb),
        "`{}` vs `{}`",
        a,
        b
    );
}

#[test]
fn test_rows_entirerow_and_columns_entirecolumn_qualifiers() {
    assert_same_effect("Rows(2).EntireRow.Delete", "Rows(2).Delete");
    assert_same_effect("Rows(2).EntireRow.Insert", "Rows(2).Insert");
    assert_same_effect("Columns(2).EntireColumn.Delete", "Columns(2).Delete");
    assert_same_effect("Columns(2).EntireColumn.Insert", "Columns(2).Insert");
}

#[test]
fn test_rows_columns_string_specs_and_whole_line_ranges() {
    assert_same_effect("Rows(\"2:3\").Delete", "Range(\"A2:A3\").EntireRow.Delete");
    assert_same_effect("Rows(\"2\").Insert", "Rows(2).Insert");
    assert_same_effect("Columns(\"B\").Delete", "Columns(2).Delete");
    assert_same_effect(
        "Columns(\"B:C\").Insert",
        "Range(\"B1:C1\").EntireColumn.Insert",
    );
    assert_same_effect("Range(\"2:3\").Delete", "Range(\"A2:A3\").EntireRow.Delete");
    assert_same_effect(
        "Range(\"$B:$C\").Delete",
        "Range(\"B1:C1\").EntireColumn.Delete",
    );
    assert_same_effect("Range(\"B:B\").Insert", "Columns(2).Insert");
}

#[test]
fn test_rows_string_spec_on_the_wrong_axis_is_an_error() {
    let src = "Sub MySub()\n    Rows(\"A:B\").Delete\nEnd Sub\n";
    let prog = parser::parse(src).unwrap();
    let mut vm = Vm::new();
    assert!(vm.run_sub(&prog, "mysub").is_err());
}

#[test]
fn test_sheet_qualified_rows_columns_and_entire_edits() {
    let setup = "    Sheets(\"Data\").Cells(1,1).Value = \"a\"\n    Sheets(\"Data\").Cells(2,1).Value = \"b\"\n    Sheets(\"Data\").Cells(3,1).Value = \"c\"\n    Sheets(\"Data\").Cells(1,2).Value = \"x\"\n    Sheets(\"Data\").Cells(1,3).Value = \"y\"\n    Cells(2,1).Value = \"keep\"\n";
    let read = "    r2 = Sheets(\"Data\").Cells(2,1).Value\n    c2 = Sheets(\"Data\").Cells(1,2).Value\n    k = Cells(2,1).Value\n";
    for (stmt, r2, c2) in [
        ("Sheets(\"Data\").Rows(2).Delete", "c", "x"),
        ("Worksheets(\"Data\").Rows(2).EntireRow.Delete", "c", "x"),
        ("Sheets(\"Data\").Range(\"A2\").EntireRow.Delete", "c", "x"),
        ("Sheets(\"Data\").Columns(\"B\").Delete", "b", "y"),
        (
            "Sheets(\"Data\").Range(\"B5\").EntireColumn.Delete",
            "b",
            "y",
        ),
    ] {
        let vm = run(&format!(
            "Sub MySub()\n{}    {}\n{}End Sub\n",
            setup, stmt, read
        ));
        assert_eq!(vm.variables["r2"], Variant::Str(r2.into()), "{}", stmt);
        assert_eq!(vm.variables["c2"], Variant::Str(c2.into()), "{}", stmt);
        // the active sheet is never the one edited
        assert_eq!(vm.variables["k"], Variant::Str("keep".into()), "{}", stmt);
    }
    let vm = run(&format!(
        "Sub MySub()\n{}    Sheets(\"Data\").Rows(2).Insert\n{}End Sub\n",
        setup, read
    ));
    assert_eq!(vm.variables["r2"], Variant::Empty);
    let vm = run(&format!(
        "Sub MySub()\n{}    ActiveSheet.Columns(1).Delete\n{}End Sub\n",
        setup, read
    ));
    assert_eq!(vm.variables["k"], Variant::Empty);
}

#[test]
fn test_sheet_qualified_rows_delete_on_a_missing_sheet_is_an_error() {
    let src = "Sub MySub()\n    Sheets(\"Nope\").Rows(2).Delete\nEnd Sub\n";
    let prog = parser::parse(src).unwrap();
    let mut vm = Vm::new();
    assert!(vm.run_sub(&prog, "mysub").is_err());
}

#[test]
fn test_parse_whole_line_spec() {
    assert_eq!(parse_whole_line_spec("2:4"), Some((Axis::Row, 2, 3)));
    assert_eq!(parse_whole_line_spec("$5:$5"), Some((Axis::Row, 5, 1)));
    assert_eq!(parse_whole_line_spec("b:d"), Some((Axis::Column, 2, 3)));
    assert_eq!(parse_whole_line_spec("AA"), Some((Axis::Column, 27, 1)));
    assert_eq!(parse_whole_line_spec("2"), None);
    assert_eq!(parse_whole_line_spec("A1:B2"), None);
    assert_eq!(parse_whole_line_spec("A:3"), None);
    assert_eq!(parse_whole_line_spec("4:2"), None);
    assert_eq!(parse_whole_line_spec("XFE"), None);
}

#[test]
fn test_entirecolumn_delete_multi_column_range() {
    // Range("A1:B1").EntireColumn spans 2 columns (A-B, not just the reference
    // cell's own column) -- mirrors test_entirerow_delete's multi-row coverage.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,2).Value = 2\n    Cells(1,3).Value = 3\n    Range(\"A1:B1\").EntireColumn.Delete\n    a = Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(3)); // old C1 shifted into A1
}

#[test]
fn test_entirerow_insert() {
    // GitHub #7: EntireRow.Insert was a silent no-op.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Range(\"A2\").EntireRow.Insert\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\n    c = Cells(3,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Empty); // new blank row
    assert_eq!(vm.variables["c"], Variant::Integer(2)); // shifted down
}

#[test]
fn test_entirecolumn_insert() {
    // GitHub #7: EntireColumn.Insert was a silent no-op.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,2).Value = 2\n    Range(\"B1\").EntireColumn.Insert\n    a = Cells(1,1).Value\n    b = Cells(1,2).Value\n    c = Cells(1,3).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Empty); // new blank column
    assert_eq!(vm.variables["c"], Variant::Integer(2)); // shifted right
}

// ── Rows(n) / Columns(n) ─────────────────────────────────────────────────

#[test]
fn test_rows_delete() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Cells(3,1).Value = 3\n    Rows(2).Delete\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(3)); // old row 3 shifted up
}

#[test]
fn test_rows_insert() {
    // GitHub #7: Rows(n).Insert was a silent no-op.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Rows(2).Insert\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\n    c = Cells(3,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Empty);
    assert_eq!(vm.variables["c"], Variant::Integer(2));
}

#[test]
fn test_columns_delete() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,2).Value = 2\n    Cells(1,3).Value = 3\n    Columns(2).Delete\n    a = Cells(1,1).Value\n    b = Cells(1,2).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(3)); // old column C shifted left
}

#[test]
fn test_columns_insert() {
    // GitHub #7: Columns(n).Insert was a silent no-op.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,2).Value = 2\n    Columns(2).Insert\n    a = Cells(1,1).Value\n    b = Cells(1,2).Value\n    c = Cells(1,3).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Empty);
    assert_eq!(vm.variables["c"], Variant::Integer(2));
}

#[test]
fn test_rows_delete_accepts_a_variable_index() {
    // Rows(n)/Columns(n) take an Expr (like Cells(row, col)), not a parse-time
    // string literal like Range(...) -- confirms a variable index actually works.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Cells(3,1).Value = 3\n    n = 2\n    Rows(n).Delete\n    a = Cells(2,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(3));
}

#[test]
fn test_range_hidden_needs_whole_rows_or_columns() {
    let vm = run("Sub MySub()\n    Range(\"A1\").EntireRow.Hidden = True\n    x = 1\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(1));
    assert!(interval_list_contains(
        &vm.xl.sheet_visibility["sheet1"].hidden_rows,
        1
    ));
    // As in Excel, a plain cell range can't be hidden.
    let prog = parser::parse("Sub MySub()\n    Range(\"A1\").Hidden = True\nEnd Sub\n").unwrap();
    assert!(Vm::new().run_sub(&prog, "mysub").is_err());
}

#[test]
fn test_range_noop_interior_color() {
    let vm = run("Sub MySub()\n    Range(\"A1:B2\").Interior.Color = 3\n    x = 2\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(2));
}

#[test]
fn test_range_noop_numberformat() {
    let vm = run("Sub MySub()\n    Range(\"A1\").NumberFormat = \"0.00\"\n    x = 3\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(3));
}

// ── Range.Delete / Range.Insert ──────────────────────────────────────────

#[test]
fn test_range_delete_shifts_up() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Cells(3,1).Value = 3\n    Cells(4,1).Value = 4\n    Range(\"A2:A2\").Delete\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\n    c = Cells(3,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(3)); // 3 shifted up
    assert_eq!(vm.variables["c"], Variant::Integer(4)); // 4 shifted up
}

#[test]
fn test_range_insert_shifts_down() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Range(\"A2:A2\").Insert\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\n    c = Cells(3,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Empty); // new empty row
    assert_eq!(vm.variables["c"], Variant::Integer(2)); // shifted down
}

// ── Range.Sort ───────────────────────────────────────────────────────────

#[test]
fn test_range_sort_ascending() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 3\n    Cells(2,1).Value = 1\n    Cells(3,1).Value = 2\n    Range(\"A1:A3\").Sort Key1:=Range(\"A1\"), Order1:=xlAscending\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\n    c = Cells(3,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert_eq!(vm.variables["c"], Variant::Integer(3));
}

#[test]
fn test_range_sort_descending() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 3\n    Cells(2,1).Value = 1\n    Cells(3,1).Value = 2\n    Range(\"A1:A3\").Sort Key1:=Range(\"A1\"), Order1:=xlDescending\n    a = Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(3));
}

#[test]
fn test_range_sort_header_yes_excludes_the_first_row() {
    // GitHub #6: Header:=xlYes was ignored -- the header row got swept into the sort.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"Name\"\n    Cells(2,1).Value = 3\n    Cells(3,1).Value = 1\n    Cells(4,1).Value = 2\n    Range(\"A1:A4\").Sort Key1:=Range(\"A1\"), Order1:=xlAscending, Header:=xlYes\n    header = Cells(1,1).Value\n    a = Cells(2,1).Value\n    b = Cells(3,1).Value\n    c = Cells(4,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["header"], Variant::Str("Name".into())); // untouched
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert_eq!(vm.variables["c"], Variant::Integer(3));
}

#[test]
fn test_range_sort_header_no_is_unchanged_from_the_default() {
    // Header:=xlNo (or omitted) must keep sorting the whole given range, same as
    // before Header:=xlYes existed -- no regression on the already-working path.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 3\n    Cells(2,1).Value = 1\n    Cells(3,1).Value = 2\n    Range(\"A1:A3\").Sort Key1:=Range(\"A1\"), Order1:=xlAscending, Header:=xlNo\n    a = Cells(1,1).Value\n    b = Cells(2,1).Value\n    c = Cells(3,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert_eq!(vm.variables["c"], Variant::Integer(3));
}

// ── GitHub #5: Range.AutoFilter ────────────────────────────────────────

#[test]
fn test_range_autofilter_hides_rows_not_matching_the_criteria() {
    // Name/Age, matching the exact GitHub #5 repro: Charlie/25, Alice/40, Bob/10,
    // Dan/25 -- Field:=2 (the 2nd column of the range, "Age") Criteria1:="25" must
    // hide rows 3 (Alice/40) and 4 (Bob/10), keep the header (row 1) and the two
    // matching rows (2, 5) visible.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"Name\"\n    Cells(1,2).Value = \"Age\"\n    \
             Cells(2,1).Value = \"Charlie\"\n    Cells(2,2).Value = 25\n    \
             Cells(3,1).Value = \"Alice\"\n    Cells(3,2).Value = 40\n    \
             Cells(4,1).Value = \"Bob\"\n    Cells(4,2).Value = 10\n    \
             Cells(5,1).Value = \"Dan\"\n    Cells(5,2).Value = 25\n    \
             Range(\"A1:B5\").AutoFilter Field:=2, Criteria1:=\"25\"\nEnd Sub\n",
    );
    let hidden = &vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows;
    assert!(
        hidden.contains(&Interval { start: 3, end: 3 }),
        "row 3 (Alice/40) must be hidden: {hidden:?}"
    );
    assert!(
        hidden.contains(&Interval { start: 4, end: 4 }),
        "row 4 (Bob/10) must be hidden: {hidden:?}"
    );
    assert!(
        !hidden.iter().any(|iv| iv.start == 1),
        "the header row must never be hidden by AutoFilter: {hidden:?}"
    );
    assert!(
        !hidden.iter().any(|iv| iv.start == 2 || iv.start == 5),
        "matching rows (Charlie/25, Dan/25) must stay visible: {hidden:?}"
    );
}

#[test]
fn test_range_autofilter_bare_form_hides_nothing() {
    // A bare .AutoFilter (no Field/Criteria1) just turns on the dropdown arrows in
    // real Excel -- no rows get hidden, matching GitHub #5's own description.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"Name\"\n    Cells(2,1).Value = \"Charlie\"\n    \
             Range(\"A1:A2\").AutoFilter\nEnd Sub\n",
    );
    assert!(
        vm.xl
            .sheet_visibility
            .get("sheet1")
            .map(|v| v.hidden_rows.is_empty())
            .unwrap_or(true),
        "bare AutoFilter must not hide any rows"
    );
}

#[test]
fn test_range_autofilter_composes_multiple_fields_and_reveals_rows() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"Name\"\n    Cells(1,2).Value = \"Age\"\n    \
             Cells(2,1).Value = \"Alice\"\n    Cells(2,2).Value = 25\n    \
             Cells(3,1).Value = \"Bob\"\n    Cells(3,2).Value = 25\n    \
             Cells(4,1).Value = \"Alice\"\n    Cells(4,2).Value = 40\n    \
             Range(\"A1:B4\").AutoFilter Field:=1, Criteria1:=\"Alice\"\n    \
             Range(\"A1:B4\").AutoFilter Field:=2, Criteria1:=\"25\"\nEnd Sub\n",
    );
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3, 4]);
    assert_eq!(
        vm.xl
            .autofilters
            .get("sheet1")
            .map(|filter| filter.columns.len()),
        Some(2)
    );
}

// ── Range clear / offset / multi-cell write / Sheets() ───────────────────

#[test]
fn test_range_clear_contents() {
    let vm =
        run("Sub MySub()\n    Cells(1,1).Value = 99\n    Range(\"A1\").ClearContents\nEnd Sub\n");
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
}

#[test]
fn test_range_clear() {
    let vm =
        run("Sub MySub()\n    Range(\"A1:A3\").Value = 5\n    Range(\"A1:A3\").Clear\nEnd Sub\n");
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
    assert_eq!(vm.get_cell(2, 1), Variant::Empty);
    assert_eq!(vm.get_cell(3, 1), Variant::Empty);
}

#[test]
fn clear_contents_preserves_cell_metadata_but_clear_removes_it() {
    let mut vm = Vm::new();
    vm.xl
        .cell_number_formats
        .entry("sheet1".to_string())
        .or_default()
        .insert((1, 1), "0.00".to_string());
    vm.xl
        .comment_cells
        .entry("sheet1".to_string())
        .or_default()
        .insert((1, 1));
    vm.set_cell_value(1, 1, Variant::Integer(7)).unwrap();
    let contents =
        parser::parse("Sub MySub()\n    Range(\"A1\").ClearContents\nEnd Sub\n").unwrap();
    vm.run_sub(&contents, "MySub").unwrap();
    assert_eq!(vm.get_cell_number_format(1, 1), Some("0.00"));
    assert!(vm.xl.comment_cells["sheet1"].contains(&(1, 1)));

    let clear = parser::parse("Sub MySub()\n    Range(\"A1\").Clear\nEnd Sub\n").unwrap();
    vm.run_sub(&clear, "MySub").unwrap();
    assert_eq!(vm.get_cell_number_format(1, 1), None);
    assert!(!vm.xl.comment_cells["sheet1"].contains(&(1, 1)));
}

#[test]
fn range_clear_invalidates_formula_dependencies_and_is_undoable() {
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(4)).unwrap();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    let program = parser::parse("Sub MySub()\n    Range(\"A1\").Clear\nEnd Sub\n").unwrap();
    vm.run_sub(&program, "MySub").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
}

#[test]
fn range_object_clear_uses_captured_sheet_and_shared_undo_path() {
    let program = parser::parse(
        "Sub MySub()\n    Set ws = Sheets(\"Sheet2\")\n    Set r = ws.Range(\"A1\")\n    \
             r.Value = 8\n    Sheets(\"Sheet1\").Activate\n    r.ClearContents\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.ensure_sheet("sheet2");
    vm.run_sub(&program, "MySub").unwrap();
    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
    assert_eq!(
        vm.xl
            .sheets
            .get("sheet2")
            .and_then(|cells| cells.get(&(1, 1)))
            .map(|cell| cell.value.clone()),
        None
    );
    assert!(vm.undo_edit());
    assert_eq!(
        vm.xl
            .sheets
            .get("sheet2")
            .and_then(|cells| cells.get(&(1, 1)))
            .map(|cell| cell.value.clone()),
        Some(Variant::Integer(8))
    );
}

#[test]
fn test_range_write_multi_cell() {
    let vm = run("Sub MySub()\n    Range(\"A1:A3\").Value = 7\nEnd Sub\n");
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(7));
}

#[test]
fn range_value_array_assignment_preserves_row_major_shape() {
    let vm = run(
        "Sub MySub()\n    Cells(1,4).Value = 11\n    Cells(1,5).Value = 12\n    Cells(2,4).Value = 21\n    Cells(2,5).Value = 22\n    Range(\"A1:B2\").Value = Range(\"D1:E2\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(11));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(12));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(21));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(22));
    assert_eq!(
        vm.read_formula_rect("sheet1", 1, 1, 2, 2),
        vec![vec![None, None], vec![None, None]]
    );
}

#[test]
fn accounting_macro_idioms_run_like_excel() {
    let vm = run("Sub MySub()\n\
                Worksheets(\"Sheet1\").Range(\"A1:C1\").Value = Array(\"acct\", \"dr\", \"cr\")\n\
                Range(\"A2:C2\").Value = Array(\"rent\", 100, Empty)\n\
                Range(\"A3:C3\").Value = Array(\"rent\", 50, 20)\n\
                Range(\"A4:C4\").Value = Array(\"\", 5, Empty)\n\
                Dim d As Object, v As Variant, i As Long\n\
                Set d = CreateObject(\"Scripting.Dictionary\")\n\
                v = Range(\"A1\").CurrentRegion.Value\n\
                For i = 2 To UBound(v, 1)\n\
                    d(v(i, 1)) = d(v(i, 1)) + v(i, 2) - v(i, 3)\n\
                Next i\n\
                d.Item(\"extra\") = 7\n\
                rent = d(\"rent\")\n\
                blank = d(\"\")\n\
                n = d.Count\n\
                With Worksheets(\"Sheet1\").Range(\"E1:E2\")\n\
                    .Value = 9\n\
                End With\n\
                total = WorksheetFunction.Sum(Worksheets(\"Sheet1\").Range(\"B:B\"))\n\
                answer = MsgBox(\"continue?\", vbYesNo + vbQuestion)\n\
                second = MsgBox(\"continue?\", vbYesNo + vbDefaultButton2)\n\
                Application.Calculate\n\
                DoEvents\n\
            End Sub\n");
    assert_eq!(vm.get_cell(1, 2), Variant::Str("dr".into()));
    assert_eq!(vm.variables["rent"], Variant::Integer(130));
    assert_eq!(vm.variables["blank"], Variant::Integer(5));
    assert_eq!(vm.variables["n"], Variant::Integer(3));
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(9));
    assert_eq!(vm.variables["total"], Variant::Integer(155));
    assert_eq!(vm.variables["answer"], Variant::Integer(6));
    assert_eq!(vm.variables["second"], Variant::Integer(7));
}

#[test]
fn msgbox_default_answer_follows_the_buttons_and_default_button() {
    assert_eq!(msgbox_default_answer(0), 1);
    assert_eq!(msgbox_default_answer(1 + 256), 2);
    assert_eq!(msgbox_default_answer(2 + 512), 5);
    assert_eq!(msgbox_default_answer(3 + 512), 2);
    assert_eq!(msgbox_default_answer(5), 4);
    assert_eq!(msgbox_default_answer(4 + 512), 6);
}

#[test]
fn range_value_single_column_values_repeat_across_a_wider_range() {
    let vm = run(
        "Sub MySub()\n    Cells(1,4).Value = 11\n    Cells(2,4).Value = 21\n    Cells(1,1).Value = 99\n    Range(\"A1:B3\").Value = Range(\"D1:D2\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(11));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(11));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(21));
    assert_eq!(vm.get_cell(3, 1), Variant::Error(ExcelError::NA));
}

#[test]
fn test_range_offset_read() {
    let vm = run(
        "Sub MySub()\n    Cells(2,2).Value = 42\n    x = Range(\"A1\").Offset(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

#[test]
fn test_range_offset_write() {
    let vm = run("Sub MySub()\n    Range(\"A1\").Offset(2,0).Value = 99\nEnd Sub\n");
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(99));
}

#[test]
fn range_offset_write_rejects_coordinates_before_row_one_or_column_one() {
    let program =
        parser::parse("Sub MySub()\n    Range(\"A1\").Offset(-1,0).Value = 99\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&program, "MySub").unwrap_err();
    assert!(err.starts_with("RangeOffsetWrite: offset resolves outside worksheet coordinates"));
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
}

#[test]
fn test_sheets_cell_write() {
    let vm = run("Sub MySub()\n    Sheets(\"Sheet1\").Cells(1,1).Value = 123\nEnd Sub\n");
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(123));
}

#[test]
fn test_sheets_cell_read() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Sheet1\").Cells(1,1).Value = 55\n    x = Sheets(\"Sheet1\").Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(55));
}

#[test]
fn test_worksheets_cell_write() {
    let vm = run("Sub MySub()\n    Worksheets(\"Data\").Cells(2,3).Value = 77\nEnd Sub\n");
    // Now routes to "data" sheet, not the active "sheet1"
    let cell = vm
        .get_sheet_cells("data")
        .and_then(|s| s.get(&(2, 3)))
        .map(|c| c.value.clone());
    assert_eq!(cell, Some(Variant::Integer(77)));
}

// ── Multi-sheet (Phase 9) ────────────────────────────────────────────────

#[test]
fn test_multisheet_write_read_different_sheets() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Sheet1\").Cells(1,1).Value = 10\n    Sheets(\"Sheet2\").Cells(1,1).Value = 20\nEnd Sub\n",
    );
    let s1 = vm
        .get_sheet_cells("sheet1")
        .and_then(|s| s.get(&(1, 1)))
        .map(|c| c.value.clone());
    let s2 = vm
        .get_sheet_cells("sheet2")
        .and_then(|s| s.get(&(1, 1)))
        .map(|c| c.value.clone());
    assert_eq!(s1, Some(Variant::Integer(10)));
    assert_eq!(s2, Some(Variant::Integer(20)));
}

#[test]
fn test_multisheet_cross_sheet_read() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Data\").Cells(1,1).Value = 42\n    x = Sheets(\"Data\").Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

#[test]
fn test_with_sheets_block() {
    let vm = run(
        "Sub MySub()\n    With Sheets(\"Sheet2\")\n        .Cells(1,1).Value = 99\n    End With\n    x = Sheets(\"Sheet2\").Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(99));
}

#[test]
fn test_with_sheets_restores_active() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    With Sheets(\"Sheet2\")\n        .Cells(1,1).Value = 2\n    End With\n    x = Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(1)); // active sheet unchanged
}

// ── Milestone B7c item 6: ThisWorkbook / ActiveWorkbook / ActiveSheet ────

#[test]
fn activesheet_cells_write_and_read_target_the_active_sheet() {
    let vm = run(
        "Sub MySub()\n    ActiveSheet.Cells(1,1).Value = 5\n    x = ActiveSheet.Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(5));
    assert_eq!(vm.variables["x"], Variant::Integer(5));
}

#[test]
fn activesheet_range_write_and_read() {
    let vm = run(
        "Sub MySub()\n    ActiveSheet.Range(\"B2\").Value = 9\n    x = ActiveSheet.Range(\"B2\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(9));
    assert_eq!(vm.variables["x"], Variant::Integer(9));
}

#[test]
fn activesheet_tracks_the_active_sheet_after_it_changes() {
    // Real VBA's ActiveSheet is dynamic — it reflects whichever sheet
    // is active *at the moment it's evaluated*, unlike a Range object
    // (which fixes its parent sheet at creation time).
    let vm = run(
        "Sub MySub()\n    With Sheets(\"Sheet2\")\n        ActiveSheet.Cells(1,1).Value = 42\n    End With\nEnd Sub\n",
    );
    let cell = vm
        .get_sheet_cells("sheet2")
        .and_then(|s| s.get(&(1, 1)))
        .map(|c| c.value.clone());
    assert_eq!(cell, Some(Variant::Integer(42)));
}

#[test]
fn thisworkbook_worksheets_cell_write_targets_the_named_sheet() {
    let vm =
        run("Sub MySub()\n    ThisWorkbook.Worksheets(\"Data\").Cells(2,3).Value = 77\nEnd Sub\n");
    let cell = vm
        .get_sheet_cells("data")
        .and_then(|s| s.get(&(2, 3)))
        .map(|c| c.value.clone());
    assert_eq!(cell, Some(Variant::Integer(77)));
}

#[test]
fn activeworkbook_worksheets_range_read_targets_the_named_sheet() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Data\").Cells(1,1).Value = 42\n    \
             x = ActiveWorkbook.Worksheets(\"Data\").Range(\"A1\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

#[test]
fn test_sheets_add() {
    let vm = run("Sub MySub()\n    Sheets.Add\n    n = 1\nEnd Sub\n");
    assert!(vm.sheet_names().len() >= 2);
    // `sheet_order` (the writer's real-order source, distinct from
    // `sheet_names()`'s alphabetical sort) must have grown by exactly
    // one entry too, and the new sheet must land at the end -- it
    // wasn't present at `Vm::new()` time.
    assert_eq!(vm.xl.sheet_order.len(), 2);
    assert!(!vm.xl.sheet_order[..1].contains(&vm.xl.sheet_order[1]));
}

#[test]
fn sheets_add_after_deleting_a_middle_sheet_does_not_collide_with_a_later_survivor() {
    // Regression for a real bug: naming a new sheet purely from
    // `self.sheets.len() + 1` collides whenever the sheet set has a
    // gap. sheet1/sheet2/sheet3 -> delete sheet2 -> len()==2 -> the old
    // code computed "sheet3", which still exists as a survivor, and
    // ensure_sheet() silently no-ops on a collision -- the Add produced
    // nothing at all, with no error.
    let vm = run("Sub MySub()\n    \
             Sheets.Add\n    \
             Sheets.Add\n    \
             Sheets(\"Sheet3\").Cells(1,1).Value = 99\n    \
             Sheets(\"Sheet2\").Delete\n    \
             Sheets.Add\n\
             End Sub\n");
    assert_eq!(
        vm.xl.sheet_order,
        vec!["sheet1", "sheet3", "sheet4"],
        "the post-delete Add must land on a fresh name, not silently no-op on \
             the sheet3 collision"
    );
    assert_eq!(
        vm.get_sheet_cells("sheet3")
            .unwrap()
            .get(&(1, 1))
            .map(|c| &c.value),
        Some(&Variant::Integer(99)),
        "sheet3's own data must survive untouched by the later Add"
    );
    assert!(vm.get_sheet_cells("sheet4").unwrap().is_empty());
}

#[test]
fn test_sheets_delete() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Sheet2\").Cells(1,1).Value = 5\n    Sheets(\"Sheet2\").Delete\n    n = 1\nEnd Sub\n",
    );
    assert!(!vm.sheet_names().contains(&"sheet2".to_string()));
    assert!(
        !vm.xl.sheet_order.contains(&"sheet2".to_string()),
        "sheet_order must drop a deleted sheet too, or the writer would still emit it"
    );
}

// ── GitHub #3: Vm::delete_sheet / Vm::ensure_sheet_at ────────────────────

#[test]
fn delete_sheet_removes_a_non_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Extra");
    vm.delete_sheet("Extra").unwrap();
    assert!(!vm.sheet_names().contains(&"extra".to_string()));
    assert!(!vm.xl.sheet_order.contains(&"extra".to_string()));
}

#[test]
fn delete_sheet_cleans_all_ten_non_identity_per_sheet_maps() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Extra");
    vm.xl
        .merged_ranges
        .insert("extra".to_string(), vec![((1, 2), (1, 4))]);
    vm.xl.sheet_visibility.insert(
        "extra".to_string(),
        SheetVisibility {
            hidden_rows: vec![Interval { start: 5, end: 5 }],
            hidden_columns: vec![],
        },
    );
    vm.xl
        .cell_style_indices
        .insert("extra".to_string(), HashMap::from([((1, 1), 3u32)]));
    vm.xl.cell_number_formats.insert(
        "extra".to_string(),
        HashMap::from([((1, 1), "0.00".to_string())]),
    );
    vm.xl.pending_number_formats.insert(
        "extra".to_string(),
        HashMap::from([((1, 1), "0.00".to_string())]),
    );
    vm.xl.pending_style_attrs.insert(
        "extra".to_string(),
        HashMap::from([(
            (1, 1),
            StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            },
        )]),
    );
    vm.xl
        .sheet_states
        .insert("extra".to_string(), SheetState::Hidden);
    vm.xl
        .row_heights
        .insert("extra".to_string(), HashMap::from([(5u32, 30.0)]));
    vm.xl
        .column_widths
        .insert("extra".to_string(), vec![(2, 4, 12.5)]);
    vm.xl
        .pending_style_copies
        .insert("extra".to_string(), HashMap::from([((1, 1), (2, 2))]));
    assert!(vm.xl.worksheet_origins.contains_key("extra"));

    vm.delete_sheet("Extra").unwrap();

    assert!(!vm.xl.merged_ranges.contains_key("extra"));
    assert!(!vm.xl.sheet_visibility.contains_key("extra"));
    assert!(!vm.xl.cell_style_indices.contains_key("extra"));
    assert!(!vm.xl.cell_number_formats.contains_key("extra"));
    assert!(!vm.xl.pending_number_formats.contains_key("extra"));
    assert!(!vm.xl.pending_style_attrs.contains_key("extra"));
    assert!(!vm.xl.pending_style_copies.contains_key("extra"));
    assert!(!vm.xl.sheet_states.contains_key("extra"));
    assert!(!vm.xl.row_heights.contains_key("extra"));
    assert!(!vm.xl.column_widths.contains_key("extra"));
    // worksheet_origins deliberately survives -- deleted_sheet_prunable_parts and
    // no_sheet_was_deleted (src/lib.rs) both detect the deletion by diffing this
    // map against the current sheet list; clearing it would blind both checks.
    assert!(vm.xl.worksheet_origins.contains_key("extra"));
}

#[test]
fn deleting_the_only_sheet_fails_and_touches_no_map() {
    let mut vm = Vm::new(); // "sheet1" is active by default
    vm.xl
        .merged_ranges
        .insert("sheet1".to_string(), vec![((1, 2), (1, 4))]);

    // Excel refuses to delete a workbook's last sheet.
    let err = vm.remove_sheet("sheet1", "Sheet1").unwrap_err();
    assert!(err.contains("at least one sheet"), "{err}");

    assert!(vm.xl.sheets.contains_key("sheet1"));
    assert!(vm.xl.merged_ranges.contains_key("sheet1"));
}

#[test]
fn deleting_the_active_sheet_activates_its_neighbour() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet2");
    vm.ensure_sheet("Sheet3");
    vm.active_sheet = "sheet2".to_string();
    vm.remove_sheet("sheet2", "Sheet2").unwrap();
    assert!(!vm.xl.sheets.contains_key("sheet2"));
    assert_eq!(vm.active_sheet, "sheet3");
    // The last tab hands over to its left neighbour.
    vm.remove_sheet("sheet3", "Sheet3").unwrap();
    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.xl.sheet_order, ["sheet1"]);
}

#[test]
fn delete_sheet_errors_on_an_unknown_name_instead_of_silently_no_opping() {
    // Unlike Sheets("Typo").Delete (which resolves via resolve_sheet_expr, never
    // validates existence, and silently no-ops), the direct API is a caller-facing
    // structural operation and should say so on a typo.
    let mut vm = Vm::new();
    let err = vm.delete_sheet("Typo").unwrap_err();
    assert!(err.contains("not found"), "unexpected error: {err}");
}

#[test]
fn ensure_sheet_at_inserts_at_the_requested_position() {
    let mut vm = Vm::new(); // starts with just "sheet1"
    vm.ensure_sheet("Second");
    vm.ensure_sheet_at("First", Some(0));
    assert_eq!(vm.xl.sheet_order, vec!["first", "sheet1", "second"]);
}

#[test]
fn ensure_sheet_at_clamps_an_out_of_range_index_instead_of_panicking() {
    let mut vm = Vm::new();
    vm.ensure_sheet_at("Later", Some(999));
    assert_eq!(vm.xl.sheet_order, vec!["sheet1", "later"]);
}

#[test]
fn ensure_sheet_at_ignores_the_index_when_the_sheet_already_exists() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Second");
    vm.ensure_sheet_at("Second", Some(0)); // already exists -- must not move it
    assert_eq!(vm.xl.sheet_order, vec!["sheet1", "second"]);
}

// ── P1 core 3: Vm::rename_sheet / Vm::move_sheet ─────────────────────────

#[test]
fn rename_sheet_updates_all_fourteen_per_sheet_maps() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    vm.xl
        .merged_ranges
        .insert("sheet1".to_string(), vec![((1, 2), (1, 4))]);
    vm.xl.sheet_visibility.insert(
        "sheet1".to_string(),
        SheetVisibility {
            hidden_rows: vec![Interval { start: 5, end: 5 }],
            hidden_columns: vec![],
        },
    );
    vm.xl
        .cell_style_indices
        .insert("sheet1".to_string(), HashMap::from([((1, 1), 3u32)]));
    vm.xl.cell_number_formats.insert(
        "sheet1".to_string(),
        HashMap::from([((1, 1), "0.00".to_string())]),
    );
    vm.xl.pending_number_formats.insert(
        "sheet1".to_string(),
        HashMap::from([((1, 1), "0.00".to_string())]),
    );
    vm.xl.pending_style_attrs.insert(
        "sheet1".to_string(),
        HashMap::from([(
            (1, 1),
            StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            },
        )]),
    );
    vm.xl
        .sheet_states
        .insert("sheet1".to_string(), SheetState::Hidden);
    vm.xl
        .row_heights
        .insert("sheet1".to_string(), HashMap::from([(5u32, 30.0)]));
    vm.xl
        .column_widths
        .insert("sheet1".to_string(), vec![(2, 4, 12.5)]);
    vm.xl
        .pending_style_copies
        .insert("sheet1".to_string(), HashMap::from([((1, 1), (2, 2))]));

    vm.rename_sheet("Sheet1", "Renamed").unwrap();

    assert!(vm.xl.sheets.contains_key("renamed"));
    assert!(!vm.xl.sheets.contains_key("sheet1"));
    assert!(vm.xl.merged_ranges.contains_key("renamed"));
    assert!(!vm.xl.merged_ranges.contains_key("sheet1"));
    assert!(vm.xl.sheet_visibility.contains_key("renamed"));
    assert!(!vm.xl.sheet_visibility.contains_key("sheet1"));
    assert!(vm.xl.cell_style_indices.contains_key("renamed"));
    assert!(!vm.xl.cell_style_indices.contains_key("sheet1"));
    assert!(vm.xl.cell_number_formats.contains_key("renamed"));
    assert!(!vm.xl.cell_number_formats.contains_key("sheet1"));
    assert!(vm.xl.pending_number_formats.contains_key("renamed"));
    assert!(!vm.xl.pending_number_formats.contains_key("sheet1"));
    assert!(vm.xl.pending_style_attrs.contains_key("renamed"));
    assert!(!vm.xl.pending_style_attrs.contains_key("sheet1"));
    assert!(vm.xl.pending_style_copies.contains_key("renamed"));
    assert!(!vm.xl.pending_style_copies.contains_key("sheet1"));
    assert_eq!(vm.xl.sheet_states.get("renamed"), Some(&SheetState::Hidden));
    assert!(!vm.xl.sheet_states.contains_key("sheet1"));
    assert_eq!(vm.row_height_on_sheet("renamed", 5), Some(30.0));
    assert_eq!(vm.row_height_on_sheet("sheet1", 5), None);
    assert_eq!(vm.column_width_on_sheet("renamed", 3), Some(12.5));
    assert_eq!(vm.column_width_on_sheet("sheet1", 3), None);
    assert!(vm.xl.worksheet_origins.contains_key("renamed"));
    assert!(!vm.xl.worksheet_origins.contains_key("sheet1"));
    assert!(vm.xl.sheet_order.contains(&"renamed".to_string()));
    assert!(!vm.xl.sheet_order.contains(&"sheet1".to_string()));
}

#[test]
fn rename_sheet_preserves_tab_position_in_sheet_order() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.ensure_sheet("C");
    assert_eq!(vm.xl.sheet_order, vec!["sheet1", "b", "c"]);
    vm.rename_sheet("B", "Renamed").unwrap();
    assert_eq!(vm.xl.sheet_order, vec!["sheet1", "renamed", "c"]);
}

#[test]
fn rename_sheet_updates_active_sheet_when_renaming_the_active_sheet() {
    let mut vm = Vm::new(); // active sheet is "sheet1"
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert_eq!(vm.active_sheet, "renamed");
    // Must not panic -- `cells()` unwraps on `self.sheets[active_sheet]`.
    assert_eq!(vm.cells().len(), 0);
}

#[test]
fn rename_sheet_does_not_touch_active_sheet_when_renaming_a_different_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.rename_sheet("Other", "Renamed").unwrap();
    assert_eq!(vm.active_sheet, "sheet1");
}

#[test]
fn rename_sheet_sets_worksheet_origins_display_name_to_the_new_name() {
    let mut vm = Vm::new();
    vm.rename_sheet("Sheet1", "NewName").unwrap();
    assert_eq!(
        vm.xl
            .worksheet_origins
            .get("newname")
            .and_then(|o| o.original_display_name.clone()),
        Some("NewName".to_string())
    );
}

#[test]
fn rename_sheet_allows_case_only_rename_of_the_same_sheet() {
    let mut vm = Vm::new();
    vm.rename_sheet("Sheet1", "SHEET1").unwrap();
    assert_eq!(
        vm.xl
            .worksheet_origins
            .get("sheet1")
            .and_then(|o| o.original_display_name.clone()),
        Some("SHEET1".to_string())
    );
}

#[test]
fn rename_sheet_errors_if_old_name_not_found() {
    let mut vm = Vm::new();
    let err = vm.rename_sheet("Typo", "New").unwrap_err();
    assert!(err.contains("not found"), "unexpected error: {err}");
}

#[test]
fn rename_sheet_errors_if_new_name_collides_with_a_different_existing_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    let err = vm.rename_sheet("Sheet1", "Other").unwrap_err();
    assert!(err.contains("already exists"), "unexpected error: {err}");
}

#[test]
fn rename_sheet_errors_on_empty_or_whitespace_new_name() {
    let mut vm = Vm::new();
    assert!(vm.rename_sheet("Sheet1", "").is_err());
    assert!(vm.rename_sheet("Sheet1", "   ").is_err());
}

#[test]
fn rename_sheet_errors_if_sheet_is_protected() {
    let mut vm = Vm::new();
    vm.xl.protected_sheets.insert("sheet1".to_string());
    let err = vm.rename_sheet("Sheet1", "New").unwrap_err();
    assert!(err.contains("protected"), "unexpected error: {err}");
}

#[test]
fn move_sheet_reorders_sheet_order_without_touching_other_maps() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.ensure_sheet("C");
    vm.xl
        .merged_ranges
        .insert("sheet1".to_string(), vec![((1, 1), (1, 1))]);
    let active_before = vm.active_sheet.clone();

    vm.move_sheet("C", 0).unwrap();

    assert_eq!(vm.xl.sheet_order, vec!["c", "sheet1", "b"]);
    assert_eq!(vm.active_sheet, active_before);
    assert!(vm.xl.merged_ranges.contains_key("sheet1"));
}

#[test]
fn move_sheet_clamps_out_of_range_index_to_the_end() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.move_sheet("Sheet1", 999).unwrap();
    assert_eq!(vm.xl.sheet_order, vec!["b", "sheet1"]);
}

#[test]
fn move_sheet_errors_if_sheet_not_found() {
    let mut vm = Vm::new();
    let err = vm.move_sheet("Typo", 0).unwrap_err();
    assert!(err.contains("not found"), "unexpected error: {err}");
}

#[test]
fn move_sheet_does_not_check_protected_sheets() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.xl.protected_sheets.insert("sheet1".to_string());
    vm.move_sheet("Sheet1", 1).unwrap();
    assert_eq!(vm.xl.sheet_order, vec!["b", "sheet1"]);
}

#[test]
fn rename_sheet_no_longer_flags_defined_names_as_stale_but_tracks_the_rename() {
    // Superseded behavior: rename_sheet used to drop <definedNames> wholesale
    // too (dropping <definedNames> wholesale on any rename), since a
    // <definedName>'s TEXT can dangle after a rename. It now instead tracks the
    // rename so `save_xlsx_impl` can rewrite that text surgically -- see
    // `internal_docs/defined-names-rename-preservation-scoping.md`.
    let mut vm = Vm::new();
    assert!(vm.xl.sheet_renames_since_load.is_empty());
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert_eq!(
        vm.xl.sheet_renames_since_load.get("sheet1"),
        Some(&"Renamed".to_string())
    );
}

#[test]
fn rename_sheet_twice_collapses_to_one_entry_mapping_original_to_final_name() {
    let mut vm = Vm::new();
    vm.rename_sheet("Sheet1", "Middle").unwrap();
    vm.rename_sheet("Middle", "Final").unwrap();
    assert_eq!(vm.xl.sheet_renames_since_load.len(), 1);
    assert_eq!(
        vm.xl.sheet_renames_since_load.get("sheet1"),
        Some(&"Final".to_string())
    );
}

#[test]
fn rename_sheet_tracks_each_distinct_sheet_separately() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.rename_sheet("Sheet1", "First").unwrap();
    vm.rename_sheet("B", "Second").unwrap();
    assert_eq!(vm.xl.sheet_renames_since_load.len(), 2);
    assert_eq!(
        vm.xl.sheet_renames_since_load.get("sheet1"),
        Some(&"First".to_string())
    );
    assert_eq!(
        vm.xl.sheet_renames_since_load.get("b"),
        Some(&"Second".to_string())
    );
}

// ── 0.14.0-A2 follow-up: rename_sheet rewrites qualifier references ─────

#[test]
fn rename_sheet_rewrites_a_qualifier_naming_it_from_another_sheet() {
    let mut vm = Vm::new(); // "sheet1" is the default sheet
    vm.ensure_sheet("Other");
    vm.set_active_sheet("Other").unwrap();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("=Sheet1!A1+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.set_active_sheet("Sheet1").unwrap();
    vm.rename_sheet("Sheet1", "Data").unwrap();
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=Data!A1+1".to_string())
    );
}

#[test]
fn rename_sheet_does_not_touch_unqualified_references_on_the_renamed_sheet_itself() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=A10+1").unwrap();
    vm.rename_sheet("Sheet1", "Data").unwrap();
    assert_eq!(
        vm.get_sheet_cells("data")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=A10+1".to_string())
    );
}

#[test]
fn rename_sheet_does_not_touch_a_qualifier_naming_a_different_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.set_active_sheet("Other").unwrap();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("=Other!A1+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.rename_sheet("Sheet1", "Data").unwrap();
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=Other!A1+1".to_string())
    );
}

#[test]
fn rename_sheet_quotes_the_new_name_in_rewritten_qualifiers_when_needed() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.set_active_sheet("Other").unwrap();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("=Sheet1!A1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.set_active_sheet("Sheet1").unwrap();
    vm.rename_sheet("Sheet1", "Sales 2026").unwrap();
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("='Sales 2026'!A1".to_string())
    );
}

// ── P2: copy_sheet ────────────────────────────────────────────────────

#[test]
fn copy_sheet_duplicates_all_twelve_per_sheet_maps() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    vm.xl
        .merged_ranges
        .insert("sheet1".to_string(), vec![((1, 2), (1, 4))]);
    vm.xl.sheet_visibility.insert(
        "sheet1".to_string(),
        SheetVisibility {
            hidden_rows: vec![Interval { start: 5, end: 5 }],
            hidden_columns: vec![],
        },
    );
    vm.xl
        .cell_style_indices
        .insert("sheet1".to_string(), HashMap::from([((1, 1), 3u32)]));
    vm.xl.cell_number_formats.insert(
        "sheet1".to_string(),
        HashMap::from([((1, 1), "0.00".to_string())]),
    );
    vm.xl.pending_number_formats.insert(
        "sheet1".to_string(),
        HashMap::from([((1, 1), "0.00".to_string())]),
    );
    vm.xl.pending_style_attrs.insert(
        "sheet1".to_string(),
        HashMap::from([(
            (1, 1),
            StyleAttrEdit {
                font: Some(reader::FontEdit {
                    bold: Some(true),
                    ..Default::default()
                }),
                ..Default::default()
            },
        )]),
    );
    vm.xl
        .sheet_states
        .insert("sheet1".to_string(), SheetState::VeryHidden);
    vm.xl
        .row_heights
        .insert("sheet1".to_string(), HashMap::from([(5u32, 30.0)]));
    vm.xl
        .column_widths
        .insert("sheet1".to_string(), vec![(2, 4, 12.5)]);
    vm.xl
        .pending_style_copies
        .insert("sheet1".to_string(), HashMap::from([((1, 1), (9, 9))]));

    vm.copy_sheet("Sheet1", "Copy").unwrap();

    // The source is untouched...
    assert!(vm.xl.sheets.contains_key("sheet1"));
    assert!(vm.xl.merged_ranges.contains_key("sheet1"));
    assert!(vm.xl.sheet_visibility.contains_key("sheet1"));
    assert!(vm.xl.cell_style_indices.contains_key("sheet1"));
    assert!(vm.xl.cell_number_formats.contains_key("sheet1"));
    assert!(vm.xl.pending_number_formats.contains_key("sheet1"));
    assert!(vm.xl.pending_style_attrs.contains_key("sheet1"));
    assert!(vm.xl.pending_style_copies.contains_key("sheet1"));
    assert_eq!(
        vm.xl.sheet_states.get("sheet1"),
        Some(&SheetState::VeryHidden)
    );
    assert_eq!(vm.row_height_on_sheet("sheet1", 5), Some(30.0));
    assert_eq!(vm.column_width_on_sheet("sheet1", 3), Some(12.5));
    // ...and the copy has all the same state, independently keyed.
    assert_eq!(vm.xl.sheets["copy"][&(1, 1)].value, Variant::Integer(42));
    assert_eq!(vm.xl.merged_ranges["copy"], vec![((1, 2), (1, 4))]);
    assert_eq!(
        vm.xl.sheet_visibility["copy"].hidden_rows,
        vec![Interval { start: 5, end: 5 }]
    );
    assert_eq!(vm.xl.cell_style_indices["copy"][&(1, 1)], 3);
    assert_eq!(vm.xl.cell_number_formats["copy"][&(1, 1)], "0.00");
    assert_eq!(vm.xl.pending_number_formats["copy"][&(1, 1)], "0.00");
    assert_eq!(
        vm.xl.pending_style_attrs["copy"][&(1, 1)]
            .font
            .as_ref()
            .unwrap()
            .bold,
        Some(true)
    );
    assert_eq!(vm.xl.pending_style_copies["copy"][&(1, 1)], (9, 9));
    assert_eq!(
        vm.xl.sheet_states.get("copy"),
        Some(&SheetState::VeryHidden)
    );
    assert_eq!(vm.row_height_on_sheet("copy", 5), Some(30.0));
    assert_eq!(vm.column_width_on_sheet("copy", 3), Some(12.5));
    assert!(vm.xl.worksheet_origins.contains_key("copy"));
}

#[test]
fn copy_sheet_leaves_the_copy_visible_when_the_source_has_no_sheet_states_entry() {
    // Sparse-map default: a source with no explicit entry (the common
    // case, an ordinary visible sheet) must not fabricate one on the copy.
    let mut vm = Vm::new();
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    assert!(!vm.xl.sheet_states.contains_key("copy"));
    assert_eq!(vm.sheet_state("Copy").unwrap(), SheetState::Visible);
}

#[test]
fn copy_sheet_is_independent_of_the_source_after_the_copy() {
    // Mutating the copy must not retroactively affect the source --
    // proves the per-sheet maps were actually cloned, not aliased.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    vm.sheet_cells_mut("copy").unwrap().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(99),
        },
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1)); // source (active sheet) unchanged
}

#[test]
fn copy_sheet_sets_original_display_name_and_no_other_origin_fields() {
    let mut vm = Vm::new();
    vm.copy_sheet("Sheet1", "MyCopy").unwrap();
    let origin = &vm.xl.worksheet_origins["mycopy"];
    assert_eq!(origin.original_display_name, Some("MyCopy".to_string()));
    assert_eq!(origin.original_sheet_id, None);
    assert_eq!(origin.original_workbook_rel_id, None);
    assert_eq!(origin.original_part_name, None);
}

#[test]
fn copy_sheet_appends_at_the_end_of_sheet_order_and_does_not_touch_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.copy_sheet("Sheet1", "Copy").unwrap(); // source is NOT the last sheet
    assert_eq!(vm.xl.sheet_order, vec!["sheet1", "b", "copy"]);
    assert_eq!(vm.active_sheet, "sheet1");
}

#[test]
fn copy_sheet_does_not_copy_protection_status() {
    let mut vm = Vm::new();
    vm.xl.protected_sheets.insert("sheet1".to_string());
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    assert!(!vm.xl.protected_sheets.contains("copy"));
}

#[test]
fn copy_sheet_errors_if_source_not_found() {
    let mut vm = Vm::new();
    let err = vm.copy_sheet("NoSuchSheet", "Copy").unwrap_err();
    assert!(err.contains("not found"), "{:?}", err);
}

#[test]
fn copy_sheet_errors_if_new_name_collides_with_an_existing_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Existing");
    let err = vm.copy_sheet("Sheet1", "Existing").unwrap_err();
    assert!(err.contains("already exists"), "{:?}", err);
}

#[test]
fn copy_sheet_errors_on_empty_or_whitespace_new_name() {
    let mut vm = Vm::new();
    assert!(vm.copy_sheet("Sheet1", "").is_err());
    assert!(vm.copy_sheet("Sheet1", "   ").is_err());
}

// ── P2: sheet visibility (whole-tab hidden/veryHidden, read-only) ───────

#[test]
fn sheet_state_defaults_to_visible_with_no_sheet_states_entry() {
    let vm = Vm::new();
    assert_eq!(vm.sheet_state("Sheet1").unwrap(), SheetState::Visible);
}

#[test]
fn sheet_state_reports_hidden_and_very_hidden() {
    let mut vm = Vm::new();
    vm.ensure_sheet("B");
    vm.xl
        .sheet_states
        .insert("sheet1".to_string(), SheetState::Hidden);
    vm.xl
        .sheet_states
        .insert("b".to_string(), SheetState::VeryHidden);
    assert_eq!(vm.sheet_state("Sheet1").unwrap(), SheetState::Hidden);
    assert_eq!(vm.sheet_state("B").unwrap(), SheetState::VeryHidden);
}

#[test]
fn sheet_state_is_case_insensitive() {
    let mut vm = Vm::new();
    vm.xl
        .sheet_states
        .insert("sheet1".to_string(), SheetState::Hidden);
    assert_eq!(vm.sheet_state("SHEET1").unwrap(), SheetState::Hidden);
}

#[test]
fn sheet_state_errors_on_an_unknown_sheet_name() {
    let vm = Vm::new();
    let err = vm.sheet_state("NoSuchSheet").unwrap_err();
    assert!(err.contains("not found"), "{:?}", err);
}

#[test]
fn sheet_id_lookup_survives_rename_and_reorder() {
    let mut vm = Vm::new();
    vm.ensure_sheet("First");
    vm.ensure_sheet("Second");
    vm.xl
        .worksheet_origins
        .get_mut("first")
        .unwrap()
        .original_sheet_id = Some("7".to_string());

    assert_eq!(vm.sheet_id("FIRST").unwrap(), Some("7".to_string()));
    assert_eq!(vm.sheet_name_for_id("7").unwrap(), "first");

    vm.rename_sheet("First", "Renamed").unwrap();
    vm.move_sheet("Renamed", 2).unwrap();

    assert_eq!(vm.sheet_id("Renamed").unwrap(), Some("7".to_string()));
    assert_eq!(vm.sheet_name_for_id("7").unwrap(), "renamed");
    assert_eq!(vm.sheet_id("Second").unwrap(), None);
    assert!(
        vm.sheet_name_for_id("missing")
            .unwrap_err()
            .contains("not found")
    );
}

#[test]
fn sheet_name_for_id_rejects_duplicate_source_ids() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Second");
    vm.xl
        .worksheet_origins
        .get_mut("second")
        .unwrap()
        .original_sheet_id = Some("7".to_string());

    vm.ensure_sheet("First");
    vm.xl
        .worksheet_origins
        .get_mut("first")
        .unwrap()
        .original_sheet_id = Some("7".to_string());

    let err = vm.sheet_name_for_id("7").unwrap_err();
    assert!(err.contains("duplicated"), "{err}");
}

#[test]
fn sheet_state_from_attr_maps_the_two_real_values() {
    assert_eq!(SheetState::from_attr(Some("hidden")), SheetState::Hidden);
    assert_eq!(
        SheetState::from_attr(Some("veryHidden")),
        SheetState::VeryHidden
    );
}

#[test]
fn sheet_state_from_attr_treats_absent_or_unrecognized_as_visible() {
    assert_eq!(SheetState::from_attr(None), SheetState::Visible);
    assert_eq!(SheetState::from_attr(Some("visible")), SheetState::Visible);
    assert_eq!(SheetState::from_attr(Some("bogus")), SheetState::Visible);
}

#[test]
fn populate_from_sheets_threads_sheet_state_into_the_vm() {
    let sheets = vec![
        WorkbookSheet {
            name: "First".to_string(),
            cells: HashMap::new(),
            sheet_id: None,
            workbook_rel_id: None,
            source_part_name: None,
            merged_ranges: Vec::new(),
            hidden_rows: Vec::new(),
            hidden_columns: Vec::new(),
            raw_style_indices: HashMap::new(),
            formulas: HashMap::new(),
            cell_number_formats: HashMap::new(),
            sheet_state: Some("hidden".to_string()),
            row_heights: HashMap::new(),
            column_widths: Vec::new(),
            row_styles: HashMap::new(),
            column_styles: Vec::new(),
            tables: Vec::new(),
            data_validations: Vec::new(),
            conditional_format_ranges: Vec::new(),
            comment_cells: Vec::new(),
            comment_notes: Vec::new(),
            autofilter: None,
        },
        WorkbookSheet {
            name: "Second".to_string(),
            cells: HashMap::new(),
            sheet_id: None,
            workbook_rel_id: None,
            source_part_name: None,
            merged_ranges: Vec::new(),
            hidden_rows: Vec::new(),
            hidden_columns: Vec::new(),
            raw_style_indices: HashMap::new(),
            formulas: HashMap::new(),
            cell_number_formats: HashMap::new(),
            sheet_state: None,
            row_heights: HashMap::new(),
            column_widths: Vec::new(),
            row_styles: HashMap::new(),
            column_styles: Vec::new(),
            tables: Vec::new(),
            data_validations: Vec::new(),
            conditional_format_ranges: Vec::new(),
            comment_cells: Vec::new(),
            comment_notes: Vec::new(),
            autofilter: None,
        },
    ];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);
    assert_eq!(vm.sheet_state("First").unwrap(), SheetState::Hidden);
    assert_eq!(vm.sheet_state("Second").unwrap(), SheetState::Visible);
    // Sparse: a visible sheet gets no entry at all, not an explicit one.
    assert!(!vm.xl.sheet_states.contains_key("second"));
}

// ── P2: row height / column width (read-only) ───────────────────────────

#[test]
fn row_height_on_sheet_returns_none_with_no_entry() {
    let vm = Vm::new();
    assert_eq!(vm.row_height_on_sheet("sheet1", 5), None);
}

#[test]
fn row_height_on_sheet_returns_the_stored_height() {
    let mut vm = Vm::new();
    vm.xl
        .row_heights
        .insert("sheet1".to_string(), HashMap::from([(5u32, 30.5)]));
    assert_eq!(vm.row_height_on_sheet("sheet1", 5), Some(30.5));
    assert_eq!(vm.row_height_on_sheet("sheet1", 6), None);
    assert_eq!(vm.row_height_on_sheet("other", 5), None);
}

#[test]
fn column_width_on_sheet_returns_none_with_no_entry() {
    let vm = Vm::new();
    assert_eq!(vm.column_width_on_sheet("sheet1", 3), None);
}

#[test]
fn column_width_on_sheet_finds_the_range_containing_the_column() {
    let mut vm = Vm::new();
    vm.xl
        .column_widths
        .insert("sheet1".to_string(), vec![(2, 4, 12.5), (7, 7, 5.0)]);
    assert_eq!(vm.column_width_on_sheet("sheet1", 2), Some(12.5));
    assert_eq!(vm.column_width_on_sheet("sheet1", 3), Some(12.5));
    assert_eq!(vm.column_width_on_sheet("sheet1", 4), Some(12.5));
    assert_eq!(vm.column_width_on_sheet("sheet1", 5), None);
    assert_eq!(vm.column_width_on_sheet("sheet1", 7), Some(5.0));
}

#[test]
fn populate_from_sheets_threads_row_heights_and_column_widths_into_the_vm() {
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::from([(3u32, 45.0)]),
        column_widths: vec![(1, 2, 8.43)],
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);
    assert_eq!(vm.row_height_on_sheet("sheet1", 3), Some(45.0));
    assert_eq!(vm.column_width_on_sheet("sheet1", 1), Some(8.43));
}

#[test]
fn populate_from_sheets_threads_row_styles_and_column_styles_into_the_vm() {
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::from([(3u32, 5u32)]),
        column_styles: vec![(1, 2, 7u32)],
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);
    assert_eq!(vm.xl.row_styles.get("sheet1").unwrap().get(&3), Some(&5));
    assert_eq!(vm.xl.column_styles.get("sheet1").unwrap(), &vec![(1, 2, 7)]);
}

#[test]
fn populate_from_sheets_does_not_create_row_heights_or_column_widths_entries_when_empty() {
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);
    assert!(!vm.xl.row_heights.contains_key("sheet1"));
    assert!(!vm.xl.column_widths.contains_key("sheet1"));
}

// ── P1 core 3: row/col insert-delete sheet-parameterized siblings ───────

#[test]
fn insert_rows_on_sheet_does_not_affect_a_different_sheet_or_change_active_sheet() {
    let mut vm = Vm::new(); // active sheet is "sheet1"
    vm.ensure_sheet("Other");
    vm.sheet_cells_mut("other").unwrap().insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(99),
        },
    );
    vm.cells_mut().insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );

    vm.insert_rows_on_sheet("other", 1, 2).unwrap();

    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(5, 1), Variant::Integer(1)); // active sheet untouched
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(7, 1))
            .unwrap()
            .value,
        Variant::Integer(99)
    ); // shifted down by 2 on the target sheet
}

#[test]
fn delete_rows_on_sheet_shifts_only_the_target_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.sheet_cells_mut("other").unwrap().insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(99),
        },
    );
    vm.cells_mut().insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );

    vm.delete_rows_on_sheet("other", 1, 2).unwrap();

    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(5, 1), Variant::Integer(1)); // active sheet untouched
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(3, 1))
            .unwrap()
            .value,
        Variant::Integer(99)
    ); // shifted up by 2 on the target sheet
}

#[test]
fn delete_rows_on_sheet_removes_the_stale_entry_at_the_pre_shift_row() {
    // Regression test for a bug caught in review: an earlier draft of
    // delete_rows_on_sheet used `retain(row < first || row > last)`, which
    // kept the pre-shift entry AND inserted a second copy at the shifted
    // position -- silent stale duplicate data. The correct predicate is
    // `retain(row < first)`, verified here.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (10, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(7),
        },
    );
    vm.delete_rows_on_sheet("sheet1", 1, 2).unwrap();
    assert_eq!(vm.get_cell(10, 1), Variant::Empty); // stale pre-shift position is gone
    assert_eq!(vm.get_cell(8, 1), Variant::Integer(7)); // correct shifted position
}

#[test]
fn insert_cols_on_sheet_does_not_affect_a_different_sheet_or_change_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.sheet_cells_mut("other").unwrap().insert(
        (1, 5),
        CellContent {
            formula: None,
            value: Variant::Integer(99),
        },
    );
    vm.cells_mut().insert(
        (1, 5),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );

    vm.insert_cols_on_sheet("other", 1, 2).unwrap();

    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(1));
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 7))
            .unwrap()
            .value,
        Variant::Integer(99)
    );
}

#[test]
fn delete_cols_on_sheet_removes_the_stale_entry_at_the_pre_shift_col() {
    // Column-axis mirror of the row-axis stale-position regression test above.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 10),
        CellContent {
            formula: None,
            value: Variant::Integer(7),
        },
    );
    vm.delete_cols_on_sheet("sheet1", 1, 2).unwrap();
    assert_eq!(vm.get_cell(1, 10), Variant::Empty);
    assert_eq!(vm.get_cell(1, 8), Variant::Integer(7));
}

// ── 0.14.0-A: structural edits shift same-sheet formula references ──────

#[test]
fn insert_rows_on_sheet_shifts_a_formula_that_stays_put_but_points_below_the_insertion() {
    // The formula cell itself (row 1) does NOT move -- only the reference
    // inside it, since row 10 is being pushed down by the insert.
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=A10+1").unwrap();
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=A12+1".to_string())
    );
}

#[test]
fn insert_rows_on_sheet_shifts_a_formula_that_itself_moves() {
    let mut vm = Vm::new();
    vm.set_cell_formula(10, 1, "=A1+1").unwrap();
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert!(!cells.contains_key(&(10, 1))); // moved away from its pre-shift position
    let moved = cells.get(&(12, 1)).unwrap();
    assert_eq!(moved.formula, Some("=A1+1".to_string())); // A1 is before the insertion point, unaffected
}

#[test]
fn delete_rows_on_sheet_turns_a_reference_into_the_deleted_band_into_ref_error() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=A5+1").unwrap();
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=#REF!+1".to_string())
    );
}

#[test]
fn insert_cols_on_sheet_shifts_only_the_column_axis_of_a_formula() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=C10+1").unwrap();
    vm.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=D10+1".to_string())
    );
}

#[test]
fn delete_cols_on_sheet_shifts_a_formula_after_the_deleted_band() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=J1+1").unwrap();
    vm.delete_cols_on_sheet("sheet1", 2, 2).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=H1+1".to_string())
    );
}

// ── 0.14.0-A4 Stage 3: move_range_on_sheet ───────────────────────────

#[test]
fn move_range_on_sheet_relocates_plain_values() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Integer(1), Variant::Integer(2)],
            vec![Variant::Integer(3), Variant::Integer(4)],
        ],
    );
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 2,
            c2: 2,
        },
        10,
        10,
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert!(!cells.contains_key(&(1, 1)));
    assert!(!cells.contains_key(&(2, 2)));
    assert_eq!(cells.get(&(10, 10)).unwrap().value, Variant::Integer(1));
    assert_eq!(cells.get(&(10, 11)).unwrap().value, Variant::Integer(2));
    assert_eq!(cells.get(&(11, 10)).unwrap().value, Variant::Integer(3));
    assert_eq!(cells.get(&(11, 11)).unwrap().value, Variant::Integer(4));
}

#[test]
fn move_range_on_sheet_leaves_an_outside_reference_in_the_moved_formula_untouched() {
    // A formula physically inside the moved block, referencing a cell
    // OUTSIDE it -- design doc §1/§2: unaffected by the move, only the
    // formula's own cell relocates.
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=Z9+1").unwrap();
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert!(!cells.contains_key(&(1, 1)));
    assert_eq!(
        cells.get(&(10, 10)).unwrap().formula,
        Some("=Z9+1".to_string())
    );
}

#[test]
fn move_range_on_sheet_follows_a_reference_from_outside_the_moved_block() {
    // A formula OUTSIDE the moved block, referencing INTO it -- must
    // follow to the new location; the referencing formula's own cell
    // does not move.
    let mut vm = Vm::new();
    vm.set_cell_formula(50, 50, "=A1+1").unwrap();
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert_eq!(
        cells.get(&(50, 50)).unwrap().formula,
        Some("=J10+1".to_string())
    );
}

#[test]
fn move_range_on_sheet_follows_an_internal_reference_via_the_same_mechanism() {
    // A formula inside the moved block referencing ANOTHER cell also
    // inside it -- design doc §1: the same follow mechanism as an
    // external reference, not a separate relative-offset rule.
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=B1+1").unwrap(); // B1 = (1, 2), also inside the moved 1,1..2,2 block
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 2,
            c2: 2,
        },
        10,
        10,
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    let moved = cells.get(&(10, 10)).unwrap();
    assert_eq!(moved.formula, Some("=K10+1".to_string()));
}

#[test]
fn move_range_on_sheet_rejects_the_whole_move_on_an_ambiguous_range_reference() {
    // SUM(A2:D2): only A2 (col 1, row 2) falls inside the moved 1x1
    // rect at (2,1) -- exactly one corner inside, the unresolved case.
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=SUM(A2:D2)").unwrap();
    vm.write_rect("sheet1", (2, 1), &[vec![Variant::Integer(42)]]);
    let err = vm
        .move_range_on_sheet(
            "sheet1",
            formula::MoveRect {
                r1: 2,
                c1: 1,
                r2: 2,
                c2: 1,
            },
            2,
            2,
        )
        .unwrap_err();
    assert!(err.contains("cannot move"), "unexpected message: {err}");
    // Nothing was mutated -- the formula, the moved-attempt cell, and
    // the destination are all exactly as before the rejected call.
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert_eq!(
        cells.get(&(1, 1)).unwrap().formula,
        Some("=SUM(A2:D2)".to_string())
    );
    assert_eq!(cells.get(&(2, 1)).unwrap().value, Variant::Integer(42));
    assert!(!cells.contains_key(&(2, 2)));
}

#[test]
fn move_range_on_sheet_handles_a_self_overlapping_move_without_data_loss() {
    // Move A1:A3 down by 1 row (to A2:A4) -- source and destination
    // overlap (A2:A3 is in both). A naive cell-by-cell copy without a
    // scratch buffer would clobber A2/A3 before reading them.
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
            vec![Variant::Integer(3)],
        ],
    );
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 3,
            c2: 1,
        },
        2,
        1,
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert!(!cells.contains_key(&(1, 1)));
    assert_eq!(cells.get(&(2, 1)).unwrap().value, Variant::Integer(1));
    assert_eq!(cells.get(&(3, 1)).unwrap().value, Variant::Integer(2));
    assert_eq!(cells.get(&(4, 1)).unwrap().value, Variant::Integer(3));
}

#[test]
fn move_range_on_sheet_overwrites_a_preexisting_destination_cell_not_part_of_the_move() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.write_rect("sheet1", (10, 10), &[vec![Variant::Integer(999)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(10, 10))
            .unwrap()
            .value,
        Variant::Integer(1)
    );
}

#[test]
fn move_range_on_sheet_with_zero_offset_is_a_noop() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        1,
        1,
    )
    .unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .value,
        Variant::Integer(1)
    );
}

#[test]
fn move_range_on_sheet_rejects_an_unknown_sheet() {
    let mut vm = Vm::new();
    assert!(
        vm.move_range_on_sheet(
            "nonexistent",
            formula::MoveRect {
                r1: 1,
                c1: 1,
                r2: 1,
                c2: 1
            },
            2,
            2
        )
        .is_err()
    );
}

#[test]
fn move_range_on_sheet_never_touches_a_qualified_reference_to_a_different_sheet() {
    // set_cell_formula evaluates immediately and can't author a new
    // cross-sheet formula (0.14.0-A2's disclosed limitation) -- insert
    // the cell directly, matching how a loaded XLSX formula is stored.
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.cells_mut().insert(
        (5, 5),
        CellContent {
            formula: Some("=Other!A1+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        20,
        20,
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    assert_eq!(
        cells.get(&(5, 5)).unwrap().formula,
        Some("=Other!A1+1".to_string())
    );
}

// ── 0.14.0-B Phase 2: merge transform ────────────────────────────────

#[test]
fn move_range_on_sheet_translates_a_merge_fully_inside_the_source() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 1, 1, 1, 2).unwrap(); // A1:B1
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 2,
        },
        10,
        10,
    )
    .unwrap();
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((10, 10), (10, 11))]
    );
}

#[test]
fn move_range_on_sheet_leaves_a_merge_fully_outside_the_source_untouched() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 1, 1, 1, 2).unwrap(); // A1:B1
    vm.write_rect("sheet1", (50, 50), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 50,
            c1: 50,
            r2: 50,
            c2: 50,
        },
        10,
        10,
    )
    .unwrap();
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((1, 1), (1, 2))]
    );
}

#[test]
fn move_range_on_sheet_rejects_the_whole_move_on_a_partially_overlapping_merge() {
    // A1:B1 -- only A1 (one corner) falls inside a 1x1 move source at
    // A1. Real Excel's behavior for this shape is unconfirmed (design
    // doc §5/§7) -- reject rather than guess, nothing mutated.
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 1, 1, 1, 2).unwrap();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    let err = vm
        .move_range_on_sheet(
            "sheet1",
            formula::MoveRect {
                r1: 1,
                c1: 1,
                r2: 1,
                c2: 1,
            },
            10,
            10,
        )
        .unwrap_err();
    assert!(
        err.contains("partially overlaps"),
        "unexpected message: {err}"
    );
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((1, 1), (1, 2))]
    );
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .value,
        Variant::Integer(1)
    );
}

#[test]
fn move_range_on_sheet_rejects_a_move_that_would_land_on_an_existing_merge() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 1, 1, 1, 2).unwrap(); // A1:B1, moving
    vm.merge_cells("sheet1", 10, 10, 10, 11).unwrap(); // J10:K10, stationary, in the way
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    let err = vm
        .move_range_on_sheet(
            "sheet1",
            formula::MoveRect {
                r1: 1,
                c1: 1,
                r2: 1,
                c2: 2,
            },
            10,
            10,
        )
        .unwrap_err();
    assert!(err.contains("overlap"), "unexpected message: {err}");
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((1, 1), (1, 2)), ((10, 10), (10, 11))]
    );
}

#[test]
fn insert_rows_on_sheet_shifts_a_merge_below_the_insertion_point() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 10, 1, 10, 2).unwrap(); // A10:B10
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((12, 1), (12, 2))]
    );
}

#[test]
fn insert_rows_on_sheet_grows_a_merge_the_insertion_lands_inside() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 3, 2, 6, 2).unwrap(); // B3:B6
    vm.insert_rows_on_sheet("sheet1", 5, 1).unwrap();
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((3, 2), (7, 2))]
    );
}

#[test]
fn delete_rows_on_sheet_shrinks_a_partially_overlapping_merge() {
    // B3:B6, delete row 4 -- clamps to B3:B5, matching the same
    // formula-range arithmetic (disclosed as unverified against real
    // Excel for this specific shape, design doc §5/§7).
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 3, 2, 6, 2).unwrap();
    vm.delete_rows_on_sheet("sheet1", 4, 1).unwrap();
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((3, 2), (5, 2))]
    );
}

#[test]
fn delete_rows_on_sheet_drops_a_merge_shrunk_to_a_single_cell() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 3, 2, 4, 2).unwrap(); // B3:B4
    vm.delete_rows_on_sheet("sheet1", 4, 1).unwrap();
    assert_eq!(vm.xl.merged_ranges.get("sheet1").unwrap(), &Vec::new());
}

#[test]
fn delete_rows_on_sheet_drops_a_merge_entirely_covered_by_the_deleted_band() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 3, 2, 4, 2).unwrap(); // B3:B4
    vm.delete_rows_on_sheet("sheet1", 1, 10).unwrap();
    assert_eq!(vm.xl.merged_ranges.get("sheet1").unwrap(), &Vec::new());
}

#[test]
fn insert_cols_on_sheet_shifts_a_merge_on_the_column_axis_only() {
    let mut vm = Vm::new();
    vm.merge_cells("sheet1", 1, 5, 2, 5).unwrap(); // E1:E2
    vm.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((1, 6), (2, 6))]
    );
}

// ── 0.14.0-B Phase 3: hidden-interval transform ──────────────────────

#[test]
fn insert_rows_on_sheet_shifts_a_hidden_row_at_or_after_the_insertion_point() {
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 10, true);
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![12]);
}

#[test]
fn insert_rows_on_sheet_does_not_shift_a_hidden_row_before_the_insertion_point() {
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 3, true);
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3]);
}

#[test]
fn insert_rows_on_sheet_never_touches_hidden_columns() {
    let mut vm = Vm::new();
    vm.set_column_hidden_on_sheet("sheet1", 4, true);
    vm.insert_rows_on_sheet("sheet1", 1, 5).unwrap();
    assert_eq!(vm.hidden_columns_on_sheet("sheet1"), vec![4]);
}

#[test]
fn delete_rows_on_sheet_shifts_a_hidden_row_after_the_deleted_band() {
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 10, true);
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![8]);
}

#[test]
fn delete_rows_on_sheet_drops_a_hidden_row_entirely_inside_the_deleted_band() {
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 5, true);
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), Vec::<u32>::new());
}

#[test]
fn delete_rows_on_sheet_shrinks_a_hidden_interval_partially_overlapping_the_deleted_band() {
    let mut vm = Vm::new();
    for row in 3..=6 {
        vm.set_row_hidden_on_sheet("sheet1", row, true); // rows 3-6 hidden
    }
    vm.delete_rows_on_sheet("sheet1", 4, 1).unwrap(); // delete row 4 only
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3, 4, 5]); // 3,5,6 shifted down by 1
}

#[test]
fn insert_cols_on_sheet_shifts_a_hidden_column_but_not_hidden_rows() {
    let mut vm = Vm::new();
    vm.set_column_hidden_on_sheet("sheet1", 10, true);
    vm.set_row_hidden_on_sheet("sheet1", 10, true);
    vm.insert_cols_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(vm.hidden_columns_on_sheet("sheet1"), vec![12]);
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![10]);
}

#[test]
fn move_range_on_sheet_never_touches_hidden_rows_or_columns() {
    // Hidden state belongs to the row/column itself, not to the cell
    // content moving through it -- a range move has nothing to do here.
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 5, true);
    vm.write_rect("sheet1", (5, 1), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 5,
            c1: 1,
            r2: 5,
            c2: 1,
        },
        50,
        50,
    )
    .unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![5]);
}

// ── 0.14.0-B Phase 4: cell_style_indices/cell_number_formats transform ──

#[test]
fn insert_rows_on_sheet_shifts_a_style_index_at_or_after_the_insertion_point() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((10, 3), 5);
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    let styles = vm.xl.cell_style_indices.get("sheet1").unwrap();
    assert!(!styles.contains_key(&(10, 3)));
    assert_eq!(styles.get(&(12, 3)), Some(&5));
}

#[test]
fn insert_rows_on_sheet_does_not_shift_a_style_index_before_the_insertion_point() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((3, 3), 5);
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.xl.cell_style_indices.get("sheet1").unwrap().get(&(3, 3)),
        Some(&5)
    );
}

#[test]
fn delete_rows_on_sheet_drops_a_style_index_inside_the_deleted_band() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((6, 3), 5);
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert!(
        !vm.xl
            .cell_style_indices
            .get("sheet1")
            .unwrap()
            .contains_key(&(6, 3))
    );
}

#[test]
fn delete_rows_on_sheet_shifts_a_number_format_after_the_deleted_band() {
    let mut vm = Vm::new();
    vm.xl
        .cell_number_formats
        .entry("sheet1".to_string())
        .or_default()
        .insert((10, 3), "yyyy-mm-dd".to_string());
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    let formats = vm.xl.cell_number_formats.get("sheet1").unwrap();
    assert!(!formats.contains_key(&(10, 3)));
    assert_eq!(formats.get(&(8, 3)), Some(&"yyyy-mm-dd".to_string()));
}

#[test]
fn delete_rows_on_sheet_shifts_a_pending_number_format_edit_too() {
    // A `set_number_format` edit not yet resolved into `cell_style_indices` (the
    // resolution happens at save time) must still move with its cell on a
    // structural edit, or the wrong cell gets the format once resolved.
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 10, 3, 10, 3, "yyyy-mm-dd");
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    let pending = vm.xl.pending_number_formats.get("sheet1").unwrap();
    assert!(!pending.contains_key(&(10, 3)));
    assert_eq!(pending.get(&(8, 3)), Some(&"yyyy-mm-dd".to_string()));
}

// ── 0.15.0-B: Vm::set_style_on_sheet ─────────────────────────────────────────

#[test]
fn set_style_on_sheet_records_a_font_edit() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        },
    );
    let pending = &vm.xl.pending_style_attrs["sheet1"][&(1, 1)];
    assert_eq!(pending.font.as_ref().unwrap().bold, Some(true));
}

#[test]
fn set_style_on_sheet_applies_to_every_cell_in_the_range() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        2,
        2,
        &StyleAttrEdit {
            protection: Some(reader::ProtectionEdit {
                locked: Some(false),
                ..Default::default()
            }),
            ..Default::default()
        },
    );
    let pending = &vm.xl.pending_style_attrs["sheet1"];
    for cell in [(1, 1), (1, 2), (2, 1), (2, 2)] {
        assert_eq!(
            pending[&cell].protection.as_ref().unwrap().locked,
            Some(false)
        );
    }
}

#[test]
fn set_style_on_sheet_merges_across_calls_instead_of_overwriting() {
    // A later fill-only call must not lose an earlier font-only call's request on
    // the same cell.
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        },
    );
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &StyleAttrEdit {
            fill: Some(FillEdit {
                color_argb: "FF4472C4".to_string(),
            }),
            ..Default::default()
        },
    );
    let pending = &vm.xl.pending_style_attrs["sheet1"][&(1, 1)];
    assert_eq!(pending.font.as_ref().unwrap().bold, Some(true));
    assert_eq!(pending.fill.as_ref().unwrap().color_argb, "FF4472C4");
}

#[test]
fn set_style_on_sheet_merges_font_sub_fields_across_calls() {
    // A later call setting only `color` on the SAME sub-struct (font) must not lose
    // an earlier call's `bold` on that same sub-struct.
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        },
    );
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &StyleAttrEdit {
            font: Some(reader::FontEdit {
                color_argb: Some("FFFF0000".to_string()),
                ..Default::default()
            }),
            ..Default::default()
        },
    );
    let font = vm.xl.pending_style_attrs["sheet1"][&(1, 1)]
        .font
        .as_ref()
        .unwrap();
    assert_eq!(font.bold, Some(true));
    assert_eq!(font.color_argb, Some("FFFF0000".to_string()));
}

#[test]
fn delete_rows_on_sheet_shifts_a_pending_style_attr_edit_too() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        10,
        3,
        10,
        3,
        &StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        },
    );
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    let pending = vm.xl.pending_style_attrs.get("sheet1").unwrap();
    assert!(!pending.contains_key(&(10, 3)));
    assert_eq!(pending[&(8, 3)].font.as_ref().unwrap().bold, Some(true));
}

#[test]
fn move_range_on_sheet_translates_a_pending_style_attr_edit_too() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &StyleAttrEdit {
            fill: Some(FillEdit {
                color_argb: "FF00FF00".to_string(),
            }),
            ..Default::default()
        },
    );
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    let pending = vm.xl.pending_style_attrs.get("sheet1").unwrap();
    assert!(!pending.contains_key(&(1, 1)));
    assert_eq!(
        pending[&(10, 10)].fill.as_ref().unwrap().color_argb,
        "FF00FF00"
    );
}

#[test]
fn copy_style_on_sheet_records_a_pending_copy_for_every_cell_in_the_range() {
    let mut vm = Vm::new();
    vm.copy_style_on_sheet("sheet1", (1, 1), 5, 5, 6, 6);
    let pending = &vm.xl.pending_style_copies["sheet1"];
    assert_eq!(pending[&(5, 5)], (1, 1));
    assert_eq!(pending[&(5, 6)], (1, 1));
    assert_eq!(pending[&(6, 5)], (1, 1));
    assert_eq!(pending[&(6, 6)], (1, 1));
}

#[test]
fn delete_rows_on_sheet_shifts_a_pending_style_copy_too() {
    let mut vm = Vm::new();
    // Destination at row 10, source at row 20 -- both above the deleted band, both
    // must shift up by 2.
    vm.copy_style_on_sheet("sheet1", (20, 3), 10, 3, 10, 3);
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    let pending = vm.xl.pending_style_copies.get("sheet1").unwrap();
    assert!(!pending.contains_key(&(10, 3)));
    assert_eq!(pending[&(8, 3)], (18, 3));
}

#[test]
fn delete_rows_on_sheet_drops_a_pending_style_copy_whose_source_was_deleted() {
    let mut vm = Vm::new();
    // Source sits INSIDE the deleted band -- the copy request has nothing left to
    // mean and must be dropped, not left pointing at a stale row.
    vm.copy_style_on_sheet("sheet1", (6, 3), 10, 3, 10, 3);
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    let still_present = vm
        .xl
        .pending_style_copies
        .get("sheet1")
        .is_some_and(|p| p.contains_key(&(8, 3)));
    assert!(!still_present);
}

#[test]
fn move_range_on_sheet_translates_a_pending_style_copy_too() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    // Destination at (1,1) will be moved; source at (50,50) stays put.
    vm.copy_style_on_sheet("sheet1", (50, 50), 1, 1, 1, 1);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    let pending = vm.xl.pending_style_copies.get("sheet1").unwrap();
    assert!(!pending.contains_key(&(1, 1)));
    assert_eq!(pending[&(10, 10)], (50, 50));
}

#[test]
fn insert_cols_on_sheet_shifts_the_column_component_only() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((5, 3), 7);
    vm.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
    let styles = vm.xl.cell_style_indices.get("sheet1").unwrap();
    assert!(!styles.contains_key(&(5, 3)));
    assert_eq!(styles.get(&(5, 4)), Some(&7));
}

#[test]
fn move_range_on_sheet_translates_a_style_index_inside_the_source() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((1, 1), 9);
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    let styles = vm.xl.cell_style_indices.get("sheet1").unwrap();
    assert!(!styles.contains_key(&(1, 1)));
    assert_eq!(styles.get(&(10, 10)), Some(&9));
}

#[test]
fn move_range_on_sheet_translates_a_pending_number_format_edit_too() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0%");
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    let pending = vm.xl.pending_number_formats.get("sheet1").unwrap();
    assert!(!pending.contains_key(&(1, 1)));
    assert_eq!(pending.get(&(10, 10)), Some(&"0%".to_string()));
}

#[test]
fn move_range_on_sheet_leaves_a_style_index_outside_the_source_untouched() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((50, 50), 9);
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    assert_eq!(
        vm.xl
            .cell_style_indices
            .get("sheet1")
            .unwrap()
            .get(&(50, 50)),
        Some(&9)
    );
}

#[test]
fn move_range_on_sheet_moved_style_index_overwrites_a_stationary_one_at_the_destination() {
    let mut vm = Vm::new();
    vm.xl
        .cell_style_indices
        .entry("sheet1".to_string())
        .or_default()
        .insert((1, 1), 1); // moving
    vm.xl
        .cell_style_indices
        .get_mut("sheet1")
        .unwrap()
        .insert((10, 10), 999); // stationary, in the way
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 1,
            c1: 1,
            r2: 1,
            c2: 1,
        },
        10,
        10,
    )
    .unwrap();
    assert_eq!(
        vm.xl
            .cell_style_indices
            .get("sheet1")
            .unwrap()
            .get(&(10, 10)),
        Some(&1)
    );
}

// ── 0.14.0-B Tier 2: row_heights/column_widths transform ─────────────

#[test]
fn insert_rows_on_sheet_shifts_a_row_height_at_or_after_the_insertion_point() {
    let mut vm = Vm::new();
    vm.xl
        .row_heights
        .entry("sheet1".to_string())
        .or_default()
        .insert(10, 30.5);
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    let heights = vm.xl.row_heights.get("sheet1").unwrap();
    assert!(!heights.contains_key(&10));
    assert_eq!(heights.get(&12), Some(&30.5));
}

#[test]
fn delete_rows_on_sheet_drops_a_row_height_inside_the_deleted_band() {
    let mut vm = Vm::new();
    vm.xl
        .row_heights
        .entry("sheet1".to_string())
        .or_default()
        .insert(5, 30.5);
    vm.delete_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert!(!vm.xl.row_heights.get("sheet1").unwrap().contains_key(&5));
}

#[test]
fn insert_cols_on_sheet_never_touches_row_heights() {
    let mut vm = Vm::new();
    vm.xl
        .row_heights
        .entry("sheet1".to_string())
        .or_default()
        .insert(10, 30.5);
    vm.insert_cols_on_sheet("sheet1", 1, 5).unwrap();
    assert_eq!(
        vm.xl.row_heights.get("sheet1").unwrap().get(&10),
        Some(&30.5)
    );
}

#[test]
fn insert_cols_on_sheet_shifts_a_column_width_at_or_after_the_insertion_point() {
    let mut vm = Vm::new();
    vm.xl
        .column_widths
        .entry("sheet1".to_string())
        .or_default()
        .push((10, 10, 12.5));
    vm.insert_cols_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.xl.column_widths.get("sheet1").unwrap(),
        &vec![(12, 12, 12.5)]
    );
}

#[test]
fn delete_cols_on_sheet_shrinks_a_column_width_range_partially_overlapping_the_deleted_band() {
    let mut vm = Vm::new();
    vm.xl
        .column_widths
        .entry("sheet1".to_string())
        .or_default()
        .push((3, 6, 12.5)); // columns C:F
    vm.delete_cols_on_sheet("sheet1", 4, 1).unwrap(); // delete column D only
    assert_eq!(
        vm.xl.column_widths.get("sheet1").unwrap(),
        &vec![(3, 5, 12.5)]
    );
}

#[test]
fn delete_cols_on_sheet_drops_a_column_width_entirely_covered_by_the_deleted_band() {
    let mut vm = Vm::new();
    vm.xl
        .column_widths
        .entry("sheet1".to_string())
        .or_default()
        .push((3, 4, 12.5));
    vm.delete_cols_on_sheet("sheet1", 1, 10).unwrap();
    assert_eq!(vm.xl.column_widths.get("sheet1").unwrap(), &Vec::new());
}

#[test]
fn insert_rows_on_sheet_never_touches_column_widths() {
    let mut vm = Vm::new();
    vm.xl
        .column_widths
        .entry("sheet1".to_string())
        .or_default()
        .push((3, 4, 12.5));
    vm.insert_rows_on_sheet("sheet1", 1, 5).unwrap();
    assert_eq!(
        vm.xl.column_widths.get("sheet1").unwrap(),
        &vec![(3, 4, 12.5)]
    );
}

#[test]
fn move_range_on_sheet_never_touches_row_heights_or_column_widths() {
    // Both belong to the row/column itself, not to the cell content
    // moving through it -- a range move has nothing to do here, same
    // reasoning already established for sheet_visibility (Phase 3).
    let mut vm = Vm::new();
    vm.xl
        .row_heights
        .entry("sheet1".to_string())
        .or_default()
        .insert(5, 30.5);
    vm.xl
        .column_widths
        .entry("sheet1".to_string())
        .or_default()
        .push((5, 5, 12.5));
    vm.write_rect("sheet1", (5, 5), &[vec![Variant::Integer(1)]]);
    vm.move_range_on_sheet(
        "sheet1",
        formula::MoveRect {
            r1: 5,
            c1: 5,
            r2: 5,
            c2: 5,
        },
        50,
        50,
    )
    .unwrap();
    assert_eq!(
        vm.xl.row_heights.get("sheet1").unwrap().get(&5),
        Some(&30.5)
    );
    assert_eq!(
        vm.xl.column_widths.get("sheet1").unwrap(),
        &vec![(5, 5, 12.5)]
    );
}

#[test]
fn structural_edit_preserves_a_formula_stored_without_a_leading_equals() {
    // Matches how XLSX-loaded formulas are stored (see reader.rs) -- a
    // rewritten formula must not gain a leading '=' it never had.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("A10+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("A12+1".to_string())
    );
}

#[test]
fn structural_edit_does_not_rewrite_formulas_on_a_different_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.set_cell_formula(1, 1, "=A10+1").unwrap(); // on "sheet1" (active)
    vm.insert_rows_on_sheet("other", 5, 2).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=A10+1".to_string())
    );
}

#[test]
fn structural_edit_leaves_a_genuinely_unparseable_formula_untouched_instead_of_erroring() {
    // External workbook references ([Book2.xlsx]Sheet1!A1) aren't
    // supported syntax (0.14.0-A2 covers same-workbook sheet qualifiers
    // only) -- the whole formula must be left exactly as-is, not
    // corrupted or dropped. (Sheet2!A1-style same-workbook qualified refs
    // now DO parse -- see the 0.14.0-A2 section below for that case.)
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("[Book2.xlsx]Sheet2!A1+A10".to_string()),
            value: Variant::Empty,
        },
    );
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("[Book2.xlsx]Sheet2!A1+A10".to_string())
    );
}

// ── 0.14.0-A2: workbook-wide sheet-qualified reference rewrite ──────────

#[test]
fn qualified_reference_on_a_different_sheet_shifts_when_its_target_sheet_is_edited() {
    let mut vm = Vm::new(); // active/default sheet is "sheet1"
    vm.ensure_sheet("Other");
    // set_cell_formula also evaluates -- and evaluate() refuses any
    // formula containing a qualified reference (cross-sheet evaluation
    // isn't supported), so a qualified-ref formula is inserted directly
    // here rather than through set_cell_formula, same as
    // structural_edit_leaves_a_genuinely_unparseable_formula_untouched...
    // does for a formula the parser itself can't handle.
    vm.sheet_cells_mut("other").unwrap().insert(
        (1, 1),
        CellContent {
            formula: Some("=Sheet1!A10+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.insert_rows_on_sheet("sheet1", 5, 1).unwrap();
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=Sheet1!A11+1".to_string())
    );
}

#[test]
fn unqualified_reference_on_a_different_sheet_is_not_shifted_by_editing_another_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.set_active_sheet("Other").unwrap();
    // A bare A10 here means Other!A10, not Sheet1!A10.
    vm.set_cell_formula(1, 1, "=A10+1").unwrap();
    vm.insert_rows_on_sheet("sheet1", 5, 1).unwrap();
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=A10+1".to_string())
    );
}

#[test]
fn qualified_reference_naming_a_sheet_other_than_the_edited_one_is_untouched() {
    // Formula lives ON sheet1 (the sheet being edited), but explicitly
    // names "Other" -- must not shift just because it's hosted there.
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("=Other!A10+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.insert_rows_on_sheet("sheet1", 5, 1).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=Other!A10+1".to_string())
    );
}

#[test]
fn quoted_sheet_name_reference_shifts_across_sheets() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sales 2026");
    vm.sheet_cells_mut("sales 2026").unwrap().insert(
        (1, 1),
        CellContent {
            formula: Some("='Sheet1'!A10+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.insert_rows_on_sheet("sheet1", 5, 1).unwrap();
    assert_eq!(
        vm.get_sheet_cells("sales 2026")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("='Sheet1'!A11+1".to_string())
    );
}

#[test]
fn qualified_reference_into_a_deleted_band_becomes_ref_error_workbook_wide() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.sheet_cells_mut("other").unwrap().insert(
        (1, 1),
        CellContent {
            formula: Some("=Sheet1!A5+1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.delete_rows_on_sheet("sheet1", 5, 1).unwrap();
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 1))
            .unwrap()
            .formula,
        Some("=Sheet1!#REF!+1".to_string())
    );
}

#[test]
fn recalculate_all_evaluates_cross_sheet_formulas_without_aborting_other_work() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.set_active_sheet("Other").unwrap();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(5),
        },
    );
    vm.set_active_sheet("sheet1").unwrap();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("=Other!A1".to_string()),
            value: Variant::Empty,
        },
    );
    vm.set_cell_formula(2, 1, "=1+1").unwrap();
    assert!(vm.recalculate_all().is_ok());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(5));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));

    vm.write_rect("Other", (1, 1), &[vec![Variant::Integer(8)]]);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(8));
}

#[test]
fn plan_spill_for_value_reports_footprint_without_mutating_the_sheet() {
    let vm = Vm::new();
    let before = vm.cells().len();
    let value = Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into());
    let plan = vm.plan_spill_for_value(2, 3, &value).unwrap().unwrap();
    assert_eq!(plan.shape, ArrayShape::new(1, 2));
    assert_eq!(plan.cell_at(0, 1), Some((2, 4)));
    assert_eq!(vm.cells().len(), before);
}

#[test]
fn plan_spill_for_value_rejects_nonempty_targets_but_allows_empty_cells() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (2, 4), &[vec![Variant::Integer(99)]]);
    let value = Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into());
    let error = vm.plan_spill_for_value(2, 3, &value).unwrap_err();
    assert!(error.contains("#SPILL!"));
    assert!(error.contains("2:4"));

    vm.write_rect("sheet1", (2, 4), &[vec![Variant::Empty]]);
    assert!(vm.plan_spill_for_value(2, 3, &value).is_ok());
    assert!(
        vm.plan_spill_for_value(2, 3, &Variant::Integer(1))
            .unwrap()
            .is_none()
    );
}

#[test]
fn apply_spill_for_value_is_atomic_and_preserves_the_anchor_formula() {
    let mut vm = Vm::new();
    vm.set_cell_formula(2, 3, "=SEQUENCE(1,2)").unwrap();
    let value = Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into());
    let rect = vm.apply_spill_for_value(2, 3, &value).unwrap();
    assert_eq!(rect.shape, ArrayShape::new(1, 2));
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(20));
    assert_eq!(
        vm.cells()
            .get(&(2, 3))
            .and_then(|cell| cell.formula.as_deref()),
        Some("=SEQUENCE(1,2)")
    );

    vm.write_rect("sheet1", (2, 5), &[vec![Variant::Integer(99)]]);
    let before = vm.read_rect("sheet1", 2, 3, 2, 5);
    let larger = Variant::Array(
        vec![
            Variant::Integer(10),
            Variant::Integer(20),
            Variant::Integer(30),
        ]
        .into(),
    );
    assert!(vm.apply_spill_for_value(2, 3, &larger).is_err());
    assert_eq!(vm.read_rect("sheet1", 2, 3, 2, 5), before);
}

#[test]
fn applying_a_new_spill_reclaims_only_the_previous_spill_cells() {
    let mut vm = Vm::new();
    let first = Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into());
    vm.apply_spill_for_value(2, 3, &first).unwrap();
    let second = Variant::Array(vec![Variant::Integer(30)].into());
    vm.apply_spill_for_value(2, 3, &second).unwrap();
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(30));
    assert_eq!(vm.get_cell(2, 4), Variant::Empty);
    assert!(!vm.cells().contains_key(&(2, 4)));
}

#[test]
fn spill_ownership_is_restored_by_edit_undo() {
    let mut vm = Vm::new();
    let first = Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into());
    vm.apply_spill_for_value(2, 3, &first).unwrap();
    vm.apply_spill_for_value(2, 3, &Variant::Array(vec![Variant::Integer(30)].into()))
        .unwrap();
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(20));
    vm.apply_spill_for_value(2, 3, &Variant::Array(vec![Variant::Integer(40)].into()))
        .unwrap();
    assert_eq!(vm.get_cell(2, 4), Variant::Empty);
}

#[test]
fn editing_an_old_spill_cell_clears_the_entire_spill_ownership() {
    let mut vm = Vm::new();
    vm.apply_spill_for_value(
        2,
        3,
        &Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into()),
    )
    .unwrap();
    vm.write_rect("sheet1", (2, 4), &[vec![Variant::Integer(99)]]);
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(99));
    assert!(
        vm.plan_spill_for_value(
            2,
            3,
            &Variant::Array(vec![Variant::Integer(1), Variant::Integer(2)].into())
        )
        .is_err()
    );
}

#[test]
fn replacing_an_anchor_formula_reclaims_its_old_spill_cells() {
    let mut vm = Vm::new();
    vm.set_cell_formula(2, 3, "=SEQUENCE(1,2)").unwrap();
    vm.apply_spill_for_value(
        2,
        3,
        &Variant::Array(vec![Variant::Integer(10), Variant::Integer(20)].into()),
    )
    .unwrap();
    vm.set_cell_formula(2, 3, "=1").unwrap();
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 4), Variant::Empty);
    assert!(!vm.cells().contains_key(&(2, 4)));
}

#[test]
fn edit_history_undoes_and_redoes_values_and_formulas_with_cache_state() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(2)]]);
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    vm.recalculate_all().unwrap();

    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(9)]]);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
    assert!(vm.can_undo_edit());

    assert!(vm.undo_edit());
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(3));
    assert!(vm.can_redo_edit());

    assert!(vm.redo_edit());
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(9));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
}

#[test]
fn a_new_edit_clears_redo_history() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(2)]]);
    assert!(vm.undo_edit());
    assert!(vm.can_redo_edit());
    vm.write_rect("sheet1", (1, 2), &[vec![Variant::Integer(3)]]);
    assert!(!vm.can_redo_edit());
}

#[test]
fn edit_transaction_abort_restores_multiple_edits_and_prior_history() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    assert!(vm.can_undo_edit());
    vm.begin_edit_transaction().unwrap();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(7)]]);
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    assert!(vm.commit_edit_transaction());
    vm.begin_edit_transaction().unwrap();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(9)]]);
    vm.set_cell_formula(1, 3, "=A1+2").unwrap();
    assert!(vm.abort_edit_transaction());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
    assert_eq!(vm.get_cell(1, 3), Variant::Empty);
    assert!(vm.can_undo_edit());
    assert!(!vm.can_redo_edit());
}

#[test]
fn committed_edit_transaction_is_one_undoable_unit() {
    let mut vm = Vm::new();
    vm.begin_edit_transaction().unwrap();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(7)]]);
    vm.write_rect("sheet1", (1, 2), &[vec![Variant::Integer(8)]]);
    assert!(vm.commit_edit_transaction());

    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
    assert!(vm.undo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
    assert_eq!(vm.get_cell(1, 2), Variant::Empty);
    assert!(!vm.can_undo_edit());
    assert!(vm.redo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
}

#[test]
fn aborted_edit_transaction_preserves_existing_redo_history() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(2)]]);
    assert!(vm.undo_edit());
    assert!(vm.can_redo_edit());

    vm.begin_edit_transaction().unwrap();
    vm.write_rect("sheet1", (1, 2), &[vec![Variant::Integer(3)]]);
    assert!(vm.abort_edit_transaction());

    assert_eq!(vm.get_cell(1, 2), Variant::Empty);
    assert!(vm.can_redo_edit());
    assert!(vm.redo_edit());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
}

#[test]
fn nested_edit_transactions_are_rejected_without_changing_state() {
    let mut vm = Vm::new();
    vm.begin_edit_transaction().unwrap();
    assert!(vm.begin_edit_transaction().is_err());
    assert!(vm.abort_edit_transaction());
    assert!(!vm.abort_edit_transaction());
}

#[test]
fn dirty_formula_recalculation_propagates_through_direct_dependencies() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    vm.set_cell_formula(1, 3, "=B1+1").unwrap();
    vm.recalculate_all().unwrap();

    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(10)]]);
    vm.recalculate_all().unwrap();

    assert_eq!(vm.get_cell(1, 2), Variant::Integer(11));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(12));
}

#[test]
fn dirty_formula_recalculation_keeps_range_dependencies_correct() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[vec![Variant::Integer(1), Variant::Integer(2)]],
    );
    vm.set_cell_formula(1, 3, "=SUM(A1:B1)").unwrap();
    vm.recalculate_all().unwrap();

    vm.write_rect("sheet1", (1, 2), &[vec![Variant::Integer(5)]]);
    vm.recalculate_all().unwrap();

    assert_eq!(vm.get_cell(1, 3), Variant::Integer(6));
}

#[test]
fn index_range_tracks_formulas_between_its_endpoints() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    vm.write_rect("data", (1, 1), &[vec![Variant::Integer(4)]]);
    vm.write_rect("data", (3, 1), &[vec![Variant::Integer(7)]]);
    vm.write_rect("data", (4, 1), &[vec![Variant::Integer(8)]]);
    vm.set_active_sheet("data").unwrap();
    vm.set_cell_formula(2, 1, "=A1+1").unwrap();
    vm.set_active_sheet("sheet1").unwrap();
    vm.set_cell_formula(1, 1, "=SUM(Data!A1:INDEX(Data!A3:A4,2))")
        .unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(24));
    vm.write_rect("data", (1, 1), &[vec![Variant::Integer(5)]]);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(26));
}

#[test]
fn dirty_recalculation_matches_a_forced_full_formula_rescan() {
    let mut dirty = Vm::new();
    dirty.write_rect(
        "sheet1",
        (1, 1),
        &[vec![Variant::Integer(2), Variant::Integer(3)]],
    );
    dirty.set_cell_formula(1, 3, "=A1+B1").unwrap();
    dirty.set_cell_formula(1, 4, "=C1*2").unwrap();
    dirty.set_cell_formula(1, 5, "=SUM(A1:D1)").unwrap();
    dirty.recalculate_all().unwrap();

    let mut full = dirty.clone();
    dirty.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(10)]]);
    full.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(10)]]);

    // Reassigning the existing formula invalidates the persistent plan without
    // changing the formula graph, providing a deterministic full-rescan oracle.
    full.set_cell_formula(1, 5, "=SUM(A1:D1)").unwrap();
    dirty.recalculate_all().unwrap();
    full.recalculate_all().unwrap();

    for col in 1..=5 {
        assert_eq!(
            dirty.get_cell(1, col),
            full.get_cell(1, col),
            "dirty/full mismatch at column {col}"
        );
    }
}

#[test]
fn single_value_edit_keeps_the_plan_and_recalculates_dependents() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 3, "=SUM(A1:B1)").unwrap();
    vm.set_cell_formula(1, 4, "=C1*2").unwrap();
    vm.recalculate_all().unwrap();

    vm.set_cell_value(1, 1, Variant::Integer(5)).unwrap();
    assert!(vm.xl.formula_plan.contains_key("sheet1"));
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(10));

    // Overwriting a formula changes the graph.
    vm.set_cell_value(1, 3, Variant::Integer(7)).unwrap();
    assert!(!vm.xl.formula_plan.contains_key("sheet1"));
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(14));
}

#[test]
fn macro_reads_see_a_value_edit_that_kept_the_plan() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    vm.recalculate_all().unwrap();
    let program = parser::parse(
        "Sub t()\nRange(\"C1\").Value = Range(\"B1\").Value\nRange(\"A1\").Value = 10\nRange(\"D1\").Value = Range(\"B1\").Value\nEnd Sub",
    )
    .unwrap();
    vm.run_sub(&program, "t").unwrap();
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(11));
}

#[test]
fn single_value_edit_rebuilds_when_a_formula_has_hidden_inputs() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 3, "=OFFSET(A1,1,0)").unwrap();
    vm.recalculate_all().unwrap();
    vm.set_cell_value(2, 1, Variant::Integer(9)).unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(9));
}

#[test]
fn dirty_formula_recalculation_respects_manual_to_automatic_transition() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    vm.recalculate_all().unwrap();
    vm.set_calc_mode(CalculationMode::Manual).unwrap();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(10)]]);
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
    vm.set_calc_mode(CalculationMode::Automatic).unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(11));
}

#[test]
fn dirty_formula_recalculation_preserves_best_effort_cycle_behavior() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=B1+1").unwrap();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();
    assert!(vm.recalculate_all().is_ok());
}

#[test]
fn range_dependencies_order_only_formula_cells_inside_the_range() {
    let cells = vec![
        (1, 1, formula::parse("=1+1").unwrap()),
        (1, 2, formula::parse("=SUM(A1:A100000)").unwrap()),
        (1, 3, formula::parse("=3+3").unwrap()),
    ];
    let order = topo_sort_formulas(&cells, None).unwrap();
    let a1 = order.iter().position(|&index| index == 0).unwrap();
    let b1 = order.iter().position(|&index| index == 1).unwrap();
    assert!(a1 < b1);
}

#[test]
fn range_dependencies_preserve_both_edges_of_a_real_multi_cell_cycle() {
    let cells = vec![
        (1, 1, formula::parse("=SUM(A2:A100000)").unwrap()),
        (2, 1, formula::parse("=A1").unwrap()),
    ];
    let index = FormulaIndex::new([(1, 1), (2, 1)].into_iter());
    let mut first = Vec::new();
    collect_formula_dependencies(&cells[0].2, &index, None, &mut first);
    let mut second = Vec::new();
    collect_formula_dependencies(&cells[1].2, &index, None, &mut second);
    assert_eq!(first, [1]);
    assert_eq!(second, [0]);
    assert_eq!(topo_sort_formulas(&cells, None).unwrap().len(), 2);
}

#[test]
fn spill_cell_dependencies_are_ordered_after_their_anchor_formula() {
    let cells = vec![
        (1, 3, formula::parse("=B1+1").unwrap()),
        (1, 1, formula::parse("=1+1").unwrap()),
    ];
    let spill = SpillRect::new(1, 1, ArrayShape::new(1, 2)).unwrap();
    let spill_rects = [((1, 1), spill)].into_iter().collect();
    let order = topo_sort_formulas(&cells, Some(&spill_rects)).unwrap();
    let dependent = order.iter().position(|&index| index == 0).unwrap();
    let anchor = order.iter().position(|&index| index == 1).unwrap();
    assert!(anchor < dependent);
}

#[test]
fn recalculate_all_with_spills_materializes_array_values_for_dependents() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=SEQUENCE(1,2)").unwrap();
    vm.set_cell_formula(1, 3, "=B1+1").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(3));
}

#[test]
fn recalculate_all_with_spills_uses_formula_shape_for_two_dimensional_arrays() {
    let mut vm = Vm::new();
    vm.set_cell_formula(2, 2, "=SEQUENCE(2,3)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(3));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(4));
    assert_eq!(vm.get_cell(3, 4), Variant::Integer(6));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(2, 2)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 3));
}

#[test]
fn recalculate_all_with_spills_uses_regression_stats_shape() {
    let mut vm = Vm::new();
    for (row, values) in [
        (1, [10, 1, 1]),
        (2, [12, 2, 1]),
        (3, [13, 1, 2]),
        (4, [15, 2, 2]),
        (5, [14, 3, 1]),
        (6, [16, 1, 3]),
    ] {
        for (column, value) in values.into_iter().enumerate() {
            vm.cells_mut().insert(
                (row, column as u32 + 1),
                CellContent {
                    formula: None,
                    value: Variant::Integer(value),
                },
            );
        }
    }
    vm.set_cell_formula(1, 5, "=LINEST(A1:A6,B1:C6,TRUE,TRUE)")
        .unwrap();
    vm.set_cell_formula(1, 10, "=TREND(A1:A6,B1:C6,B1:C2)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 5)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(5, 3));
    match vm.get_cell(1, 5) {
        Variant::Float(value) => assert!((value - 3.0).abs() < 1e-9),
        other => panic!("unexpected LINEST coefficient: {other:?}"),
    }
    let trend_rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 10)))
        .copied()
        .unwrap();
    assert_eq!(trend_rect.shape, ArrayShape::new(2, 1));
}

#[test]
fn recalculate_all_with_spills_uses_frequency_vertical_shape() {
    let mut vm = Vm::new();
    for (row, value) in [1, 2, 2, 3, 4, 5, 100, 3].into_iter().enumerate() {
        vm.cells_mut().insert(
            (row as u32 + 1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(value),
            },
        );
    }
    for (row, value) in [2, 3, 5].into_iter().enumerate() {
        vm.cells_mut().insert(
            (row as u32 + 1, 2),
            CellContent {
                formula: None,
                value: Variant::Integer(value),
            },
        );
    }
    vm.set_cell_formula(1, 4, "=FREQUENCY(A1:A8,B1:B3)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 4)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(4, 1));
    assert_eq!(vm.get_cell(4, 4), Variant::Integer(1));
}

#[test]
fn recalculate_all_with_spills_uses_mode_mult_vertical_shape() {
    let mut vm = Vm::new();
    for (row, value) in [1, 1, 2, 2, 3].into_iter().enumerate() {
        vm.cells_mut().insert(
            (row as u32 + 1, 1),
            CellContent {
                formula: None,
                value: Variant::Integer(value),
            },
        );
    }
    vm.set_cell_formula(1, 3, "=MODE.MULT(A1:A5)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 3)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 1));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(2));
}

#[test]
fn recalculate_all_with_spills_uses_transpose_shape_for_range_arrays() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    vm.cells_mut().insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(20),
        },
    );
    vm.set_cell_formula(2, 2, "=TRANSPOSE(A1:B1)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(10));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(20));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(2, 2)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 1));
}

#[test]
fn recalculate_all_with_spills_uses_textsplit_row_shape() {
    let mut vm = Vm::new();
    vm.set_cell_formula(2, 2, "=TEXTSPLIT(\"a,b;c,d\",\",\",\";\")")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(2, 2), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(2, 3), Variant::Str("b".into()));
    assert_eq!(vm.get_cell(3, 2), Variant::Str("c".into()));
    assert_eq!(vm.get_cell(3, 3), Variant::Str("d".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(2, 2)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 2));
}

#[test]
fn recalculate_all_with_spills_uses_groupby_composite_key_shape() {
    let mut vm = Vm::new();
    for (row, (first, second, value)) in
        [(1, ("a", "x", 1)), (2, ("a", "y", 2)), (3, ("b", "x", 3))]
    {
        vm.set_cell_value(row, 1, Variant::Str(first.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(second.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(1, 5, "=GROUPBY(A1:B3,C1:C3,\"SUM\",,0)")
        .unwrap();
    vm.recalculate_all().unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(1, 6), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 7), Variant::Integer(1));
    assert_eq!(vm.get_cell(3, 5), Variant::Str("b".into()));
    assert_eq!(vm.get_cell(3, 7), Variant::Integer(3));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 5)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(3, 3));
}

#[test]
fn recalculate_all_with_spills_uses_groupby_reducer_vector_shape() {
    let mut vm = Vm::new();
    for (row, (key, value)) in [(1, ("a", 1)), (2, ("a", 3)), (3, ("b", 5))] {
        vm.set_cell_value(row, 1, Variant::Str(key.into())).unwrap();
        vm.set_cell_value(row, 2, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(1, 4, "=GROUPBY(A1:A3,B1:B3,HSTACK(SUM,AVERAGE),,0)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 4), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 6), Variant::Float(2.0));
    assert_eq!(vm.get_cell(2, 4), Variant::Str("b".into()));
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(5));
    assert_eq!(vm.get_cell(2, 6), Variant::Float(5.0));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 4)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 3));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_multi_value_shape() {
    let mut vm = Vm::new();
    for (row, (row_key, col_key, first, second)) in [
        (1, ("a", "x", 1, 10)),
        (2, ("a", "y", 2, 20)),
        (3, ("b", "x", 3, 30)),
        (4, ("b", "y", 4, 40)),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(row_key.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(col_key.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Integer(first)).unwrap();
        vm.set_cell_value(row, 4, Variant::Integer(second)).unwrap();
    }
    vm.set_cell_formula(1, 6, "=PIVOTBY(A1:A4,B1:B4,C1:D4,\"SUM\",,0,,0)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 6), Variant::Empty);
    assert_eq!(vm.get_cell(1, 7), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 8), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 9), Variant::Str("y".into()));
    assert_eq!(vm.get_cell(1, 10), Variant::Str("y".into()));
    assert_eq!(vm.get_cell(2, 6), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(2, 7), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 8), Variant::Integer(10));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 6)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(3, 5));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_reducer_vector_shape() {
    let mut vm = Vm::new();
    for (row, (row_key, col_key, value)) in [
        (1, ("a", "x", 1)),
        (2, ("a", "y", 2)),
        (3, ("b", "x", 3)),
        (4, ("b", "y", 4)),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(row_key.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(col_key.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(
        1,
        5,
        "=PIVOTBY(A1:A4,B1:B4,C1:C4,HSTACK(SUM,AVERAGE),,0,,0)",
    )
    .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Empty);
    assert_eq!(vm.get_cell(1, 6), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 7), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 8), Variant::Str("y".into()));
    assert_eq!(vm.get_cell(1, 9), Variant::Str("y".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 5)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(3, 5));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_vertical_reducer_shape() {
    let mut vm = Vm::new();
    for (row, (row_key, col_key, value)) in [
        (1, ("a", "x", 1)),
        (2, ("a", "y", 2)),
        (3, ("b", "x", 3)),
        (4, ("b", "y", 4)),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(row_key.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(col_key.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(
        1,
        5,
        "=PIVOTBY(A1:A4,B1:B4,C1:C4,VSTACK(SUM,AVERAGE),,0,,0)",
    )
    .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Empty);
    assert_eq!(vm.get_cell(1, 6), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 7), Variant::Str("y".into()));
    assert_eq!(vm.get_cell(2, 5), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(3, 5), Variant::Str("a".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 5)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(5, 3));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_input_header_shape() {
    let mut vm = Vm::new();
    for (row, (row_key, col_key, value)) in [
        (1, ("Category", "Year", "Amount")),
        (2, ("a", "x", "1")),
        (3, ("a", "y", "2")),
        (4, ("b", "x", "3")),
        (5, ("b", "y", "4")),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(row_key.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(col_key.into()))
            .unwrap();
        vm.set_cell_value(
            row,
            3,
            if row == 1 {
                Variant::Str(value.into())
            } else {
                Variant::Integer(value.parse().unwrap())
            },
        )
        .unwrap();
    }
    vm.set_cell_formula(1, 5, "=PIVOTBY(A1:A5,B1:B5,C1:C5,SUM,1,0,,0)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(2, 5), Variant::Str("b".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 5)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 3));
    vm.set_cell_formula(10, 5, "=PIVOTBY(A1:A5,B1:B5,C1:C5,SUM,,0,,0)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(10, 5), Variant::Str("a".into()));
    let automatic_rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(10, 5)))
        .copied()
        .unwrap();
    assert_eq!(automatic_rect.shape, ArrayShape::new(2, 3));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_composite_field_shape() {
    let mut vm = Vm::new();
    for (row, (first, second, col_key, value)) in [
        (1, ("a", "x", "x", 10)),
        (2, ("a", "y", "y", 20)),
        (3, ("b", "x", "x", 30)),
        (4, ("b", "y", "y", 40)),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(first.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(second.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Str(col_key.into()))
            .unwrap();
        vm.set_cell_value(row, 4, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(1, 6, "=PIVOTBY(A1:B4,C1:C4,D1:D4,\"SUM\",,0,,0)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 6), Variant::Empty);
    assert_eq!(vm.get_cell(1, 7), Variant::Empty);
    assert_eq!(vm.get_cell(1, 8), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(1, 9), Variant::Str("y".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 6)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(5, 4));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_row_subtotal_shape() {
    let mut vm = Vm::new();
    for (row, (first, second, col_key, value)) in [
        (1, ("a", "x", "x", 10)),
        (2, ("a", "y", "y", 20)),
        (3, ("b", "x", "x", 30)),
        (4, ("b", "y", "y", 40)),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(first.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(second.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Str(col_key.into()))
            .unwrap();
        vm.set_cell_value(row, 4, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(1, 6, "=PIVOTBY(A1:B4,C1:C4,D1:D4,\"SUM\",0,2,1,0)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(3, 6), Variant::Str("a".into()));
    assert_eq!(vm.get_cell(3, 7), Variant::Str("Subtotal".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 6)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(6, 5));
}

#[test]
fn recalculate_all_with_spills_uses_pivotby_column_subtotal_shape() {
    let mut vm = Vm::new();
    for (row, (row_key, parent, child, value)) in [
        (1, ("a", "p", "x", 1)),
        (2, ("a", "p", "y", 2)),
        (3, ("a", "q", "x", 3)),
        (4, ("a", "q", "y", 4)),
    ] {
        vm.set_cell_value(row, 1, Variant::Str(row_key.into()))
            .unwrap();
        vm.set_cell_value(row, 2, Variant::Str(parent.into()))
            .unwrap();
        vm.set_cell_value(row, 3, Variant::Str(child.into()))
            .unwrap();
        vm.set_cell_value(row, 4, Variant::Integer(value)).unwrap();
    }
    vm.set_cell_formula(1, 6, "=PIVOTBY(A1:A4,B1:C4,D1:D4,\"SUM\",0,0,1,2)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 6)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 8));
}

#[test]
fn recalculate_all_with_spills_propagates_vstack_shapes() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=VSTACK(SEQUENCE(2,2),SEQUENCE(2,2))")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(4));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(4, 2), Variant::Integer(4));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 1)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(4, 2));

    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=HSTACK(SEQUENCE(2,1),SEQUENCE(2,1))")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(2));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 1)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 2));
}

#[test]
fn recalculate_all_with_spills_uses_filter_source_width() {
    let mut vm = Vm::new();
    for (position, value) in [
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("a".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("b".into())),
        ((3, 1), Variant::Integer(3)),
        ((3, 2), Variant::Str("c".into())),
    ] {
        vm.cells_mut().insert(
            position,
            CellContent {
                formula: None,
                value,
            },
        );
    }
    vm.set_cell_formula(1, 4, "=FILTER(A1:B3,A1:A3>1)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 5), Variant::Str("b".into()));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(3));
    assert_eq!(vm.get_cell(2, 5), Variant::Str("c".into()));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 4)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 2));
}

#[test]
fn recalculate_all_with_spills_restores_generated_filter_column_shape() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=FILTER(SEQUENCE(2,3),SEQUENCE(1,3))")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(3));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(4));
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(6));
    let rect = vm
        .xl
        .spill_rects
        .get("sheet1")
        .and_then(|anchors| anchors.get(&(1, 1)))
        .copied()
        .unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 3));
}

#[test]
fn recalculate_all_with_spills_keeps_one_column_take_and_drop_vertical() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=TAKE(SEQUENCE(5),3)").unwrap();
    vm.set_cell_formula(1, 3, "=DROP(SEQUENCE(5),2)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(3));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(5));
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 1)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(3, 1)
    );
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 3)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(3, 1)
    );
}

#[test]
fn recalculate_all_with_spills_restores_unique_sort_and_flatten_axes() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=UNIQUE(SEQUENCE(3))").unwrap();
    vm.set_cell_formula(1, 3, "=SORT(SEQUENCE(3))").unwrap();
    vm.set_cell_formula(1, 5, "=TOCOL(SEQUENCE(2,2))").unwrap();
    vm.set_cell_formula(1, 7, "=TOROW(SEQUENCE(2,2))").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(3));
    assert_eq!(vm.get_cell(4, 5), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 10), Variant::Integer(4));
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 1)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(3, 1)
    );
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 7)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(1, 4)
    );
}

#[test]
fn recalculate_all_with_spills_restores_index_array_shapes() {
    let mut vm = Vm::new();
    for (position, value) in [
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Integer(2)),
        ((2, 1), Variant::Integer(3)),
        ((2, 2), Variant::Integer(4)),
    ] {
        vm.cells_mut().insert(
            position,
            CellContent {
                formula: None,
                value,
            },
        );
    }
    vm.set_cell_formula(1, 4, "=INDEX(A1:B2,0,0)").unwrap();
    vm.set_cell_formula(1, 7, "=INDEX(A1:B2,0,2)").unwrap();
    vm.set_cell_formula(1, 9, "=INDEX(A1:B2,2,0)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(3));
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 7), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 7), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 9), Variant::Integer(3));
    assert_eq!(vm.get_cell(1, 10), Variant::Integer(4));
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 4)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(2, 2)
    );
}

#[test]
fn recalculate_all_with_spills_restores_choose_axes_for_two_dimensional_arrays() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=CHOOSECOLS(SEQUENCE(2,3),3,1)")
        .unwrap();
    vm.set_cell_formula(1, 5, "=CHOOSEROWS(SEQUENCE(2,3),2)")
        .unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(6));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 7), Variant::Integer(6));
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 1)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(2, 2)
    );
    assert_eq!(
        vm.xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 5)))
            .copied()
            .unwrap()
            .shape,
        ArrayShape::new(1, 3)
    );
}

#[test]
fn recalculate_all_with_spills_rejects_overlapping_array_anchors_before_writing() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=SEQUENCE(1,2)").unwrap();
    vm.set_cell_formula(1, 2, "=SEQUENCE(1,2)").unwrap();
    let before = vm.cells().len();
    let error = vm.recalculate_all_with_spills().unwrap_err();
    assert!(error.contains("#SPILL!"));
    assert_eq!(vm.cells().len(), before);
}

#[test]
fn recalculate_all_with_spills_rolls_back_prior_sheets_on_later_collision() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=SEQUENCE(1,2)").unwrap();
    vm.ensure_sheet("Other");
    vm.set_active_sheet("Other").unwrap();
    vm.set_cell_formula(1, 1, "=SEQUENCE(1,2)").unwrap();
    vm.write_rect("Other", (1, 2), &[vec![Variant::Integer(99)]]);
    vm.set_active_sheet("sheet1").unwrap();

    let error = vm.recalculate_all_with_spills().unwrap_err();
    assert!(error.contains("#SPILL!"));
    assert_eq!(vm.active_sheet, "sheet1");
    // The formula's cached array value exists before materialization; the
    // rollback contract is that only the derived spill cells disappear.
    assert_eq!(
        vm.get_cell(1, 1),
        Variant::Array(vec![Variant::Integer(1), Variant::Integer(2)].into())
    );
    assert_eq!(vm.get_cell(1, 2), Variant::Empty);
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 2))
            .map(|cell| &cell.value),
        Some(&Variant::Integer(99))
    );
    assert!(vm.xl.spill_rects.values().all(HashMap::is_empty));
}

#[test]
fn recalculate_all_with_spills_materializes_each_sheet_and_restores_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.set_active_sheet("other").unwrap();
    vm.set_cell_formula(1, 1, "=SEQUENCE(1,2)").unwrap();
    vm.set_active_sheet("sheet1").unwrap();
    vm.set_cell_formula(1, 1, "=SEQUENCE(1,2)").unwrap();

    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    assert_eq!(
        vm.get_sheet_cells("other")
            .unwrap()
            .get(&(1, 2))
            .map(|cell| &cell.value),
        Some(&Variant::Integer(2))
    );
}

#[test]
fn apply_spill_matrix_preserves_two_dimensional_shape_and_anchor_formula() {
    let mut vm = Vm::new();
    vm.set_cell_formula(2, 2, "=TRANSPOSE(A1:B1)").unwrap();
    let matrix = vec![vec![Variant::Integer(10)], vec![Variant::Integer(20)]];
    let rect = vm.apply_spill_matrix(2, 2, &matrix).unwrap();
    assert_eq!(rect.shape, ArrayShape::new(2, 1));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(10));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(20));
    assert_eq!(
        vm.cells()
            .get(&(2, 2))
            .and_then(|cell| cell.formula.as_deref()),
        Some("=TRANSPOSE(A1:B1)")
    );
}

#[test]
fn apply_spill_matrix_rejects_ragged_input_before_mutation() {
    let mut vm = Vm::new();
    let before = vm.cells().len();
    let matrix = vec![
        vec![Variant::Integer(1)],
        vec![Variant::Integer(2), Variant::Integer(3)],
    ];
    assert!(vm.apply_spill_matrix(1, 1, &matrix).is_err());
    assert_eq!(vm.cells().len(), before);
}

#[test]
fn formula_ast_cache_refreshes_after_a_direct_formula_text_change() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=1+1").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));

    vm.cells_mut().get_mut(&(1, 1)).unwrap().formula = Some("=2+2".to_string());
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
    assert_eq!(
        vm.xl.formula_ast_cache["sheet1"][&(1, 1)].0,
        "=2+2".to_string()
    );
}

#[test]
fn formula_ast_cache_drops_entries_when_formula_cells_are_removed() {
    let mut vm = Vm::new();
    vm.set_cell_formula(1, 1, "=1+1").unwrap();
    assert!(vm.xl.formula_ast_cache["sheet1"].contains_key(&(1, 1)));
    vm.cells_mut().remove(&(1, 1));
    vm.recalculate_all().unwrap();
    assert!(!vm.xl.formula_ast_cache["sheet1"].contains_key(&(1, 1)));
}

// ── P1 remainder: sort_range_on_sheet (extracted from Stmt::RangeSort) ──

#[test]
fn sort_range_on_sheet_does_not_affect_a_different_sheet_or_change_active_sheet() {
    let mut vm = Vm::new(); // active sheet is "sheet1"
    vm.ensure_sheet("Other");
    vm.write_rect(
        "other",
        (1, 1),
        &[
            vec![Variant::Integer(3)],
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
        ],
    );
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(99)]]);

    vm.sort_range_on_sheet("other", 1, 1, 3, 1, 1, false, false);

    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(99)); // active sheet untouched
    assert_eq!(
        vm.iter_rows_values("other", 1, Some(3), 1, Some(1)),
        vec![
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
            vec![Variant::Integer(3)],
        ]
    );
}

#[test]
fn sort_range_on_sheet_sorts_ascending_and_descending() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Integer(3)],
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
        ],
    );
    vm.sort_range_on_sheet("sheet1", 1, 1, 3, 1, 1, false, false);
    assert_eq!(
        vm.iter_rows_values("sheet1", 1, Some(3), 1, Some(1)),
        vec![
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
            vec![Variant::Integer(3)],
        ]
    );

    let mut vm2 = Vm::new();
    vm2.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Integer(3)],
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
        ],
    );
    vm2.sort_range_on_sheet("sheet1", 1, 1, 3, 1, 1, true, false);
    assert_eq!(
        vm2.iter_rows_values("sheet1", 1, Some(3), 1, Some(1)),
        vec![
            vec![Variant::Integer(3)],
            vec![Variant::Integer(2)],
            vec![Variant::Integer(1)],
        ]
    );
}

#[test]
fn sort_range_on_sheet_excludes_the_header_row() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Integer(9)], // header -- must stay at row 1
            vec![Variant::Integer(3)],
            vec![Variant::Integer(1)],
        ],
    );
    vm.sort_range_on_sheet("sheet1", 1, 1, 3, 1, 1, false, true);
    assert_eq!(
        vm.iter_rows_values("sheet1", 1, Some(3), 1, Some(1)),
        vec![
            vec![Variant::Integer(9)],
            vec![Variant::Integer(1)],
            vec![Variant::Integer(3)],
        ]
    );
}

#[test]
fn sort_range_on_sheet_with_an_out_of_range_key_col_clamps_via_saturating_sub() {
    // Pins the preserved (not fixed) VBA-path behavior: a key_col below
    // the range's own c1 saturates to offset 0 instead of erroring, so
    // it silently sorts by the range's first column. This must not
    // change without a conscious decision -- PyVm::sort_range validates
    // key_col explicitly instead of inheriting this clamp.
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 2), // range starts at column 2 (B)
        &[
            vec![Variant::Integer(3)],
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
        ],
    );
    vm.sort_range_on_sheet("sheet1", 1, 2, 3, 2, 1, false, false); // key_col=1 < c1=2
    assert_eq!(
        vm.iter_rows_values("sheet1", 1, Some(3), 2, Some(2)),
        vec![
            vec![Variant::Integer(1)],
            vec![Variant::Integer(2)],
            vec![Variant::Integer(3)],
        ]
    );
}

// ── Milestone B6a: strict_resolution + resolution-failure evidence ──────

#[test]
fn sheet_range_write_and_read_round_trip() {
    // New Milestone B6a construct: Sheets(name).Range(addr) — previously
    // only .Cells(r,c) was supported off a sheet name.
    let vm = run(
        "Sub MySub()\n    Sheets(\"Sheet2\").Range(\"B2\").Value = 123\n    x = Sheets(\"Sheet2\").Range(\"B2\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(123));
}

#[test]
fn strict_mode_write_to_a_missing_sheet_is_a_resolution_failure_not_auto_vivify() {
    let prog = parser::parse(
        "Sub MySub()\n    Worksheets(\"NoSuchSheet\").Cells(1,1).Value = 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.strict_resolution = true;
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Sheet 'NoSuchSheet' not found");
    assert!(
        !vm.sheet_names().contains(&"nosuchsheet".to_string()),
        "strict mode must not auto-vivify"
    );
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::WorksheetNotFound(e)) => {
            assert_eq!(e.requested, "NoSuchSheet");
            assert!(e.available.contains(&"sheet1".to_string()));
        }
        other => panic!("expected WorksheetNotFound, got {:?}", other),
    }
}

#[test]
fn non_strict_mode_write_to_a_missing_sheet_still_auto_vivifies() {
    // Confirms strict_resolution is opt-in only — every existing caller
    // (default: false) keeps today's convenience behavior unchanged.
    let prog =
        parser::parse("Sub MySub()\n    Worksheets(\"NewSheet\").Cells(1,1).Value = 42\nEnd Sub\n")
            .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(
        vm.get_sheet_cells("newsheet")
            .and_then(|s| s.get(&(1, 1)))
            .map(|c| c.value.clone()),
        Some(Variant::Integer(42))
    );
}

#[test]
fn strict_mode_read_from_a_missing_sheet_is_a_resolution_failure_not_empty() {
    let prog = parser::parse(
        "Sub MySub()\n    x = Worksheets(\"NoSuchSheet\").Cells(1,1).Value\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.strict_resolution = true;
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Sheet 'NoSuchSheet' not found");
}

#[test]
fn non_strict_mode_read_from_a_missing_sheet_is_still_silently_empty() {
    let prog = parser::parse(
        "Sub MySub()\n    x = Worksheets(\"NoSuchSheet\").Cells(1,1).Value\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.variables["x"], Variant::Empty);
}

#[test]
fn strict_mode_with_sheets_on_a_missing_sheet_is_a_resolution_failure() {
    // `With Sheets("...")` parses its sheet name to a plain lowercased
    // String (unlike the Expr-based Sheets(...)/Worksheets(...) forms
    // above) — left untouched by B6a, so the evidence shows the
    // already-lowercased name here, not the as-written case.
    let prog = parser::parse("Sub MySub()\n    With Sheets(\"NoSuchSheet\")\n        .Cells(1,1).Value = 1\n    End With\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.strict_resolution = true;
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Sheet 'nosuchsheet' not found");
}

fn messages_of(code: &str) -> Vec<String> {
    let mut vm = run(code);
    vm.take_messages()
}

#[test]
fn computed_range_addresses_read_and_write() {
    let mut vm = run(concat!(
        "Sub MySub()\n",
        "    Dim n As Long, addr As String\n",
        "    For n = 1 To 3\n",
        "        Range(\"A\" & n).Value = n * 10\n",
        "    Next n\n",
        "    addr = \"B2\"\n",
        "    Range(addr) = \"x\"\n",
        "    Range(Cells(1, 3), Cells(2, 4)).Value = 7\n",
        "    Range(\"E1\", \"E2\").Value = \"e\"\n",
        "    MsgBox Range(\"A\" & 2).Value & Range(addr).Value\n",
        "    MsgBox WorksheetFunction.Sum(Range(\"A1:A\" & 3))\n",
        "    n = 1\n",
        "    Do While Range(\"A\" & n).Value <> \"\"\n",
        "        n = n + 1\n",
        "    Loop\n",
        "    MsgBox n\n",
        "    If n > 1 Then Range(\"F\" & n).Value = \"single\"\n",
        "    Range(\"A\" & 3).ClearContents\n",
        "End Sub\n",
    ));
    assert_eq!(vm.take_messages(), vec!["20x", "60", "4"]);
    assert_eq!(vm.get_cell(4, 6), Variant::Str("single".into()));
    assert_eq!(vm.get_cell(3, 1), Variant::Empty);
    for (r, c) in [(1, 3), (1, 4), (2, 3), (2, 4)] {
        assert_eq!(vm.get_cell(r, c), Variant::Integer(7));
    }
    assert_eq!(vm.get_cell(2, 5), Variant::Str("e".into()));
}

#[test]
fn computed_range_addresses_in_set_with_and_for_each() {
    let messages = messages_of(concat!(
        "Sub MySub()\n",
        "    Dim r As Range, c, i As Long, total As Long\n",
        "    i = 3\n",
        "    Range(\"A1:A3\").Value = 5\n",
        "    Set r = Range(\"A\" & i)\n",
        "    MsgBox r.Address\n",
        "    With Range(\"B\" & i)\n",
        "        .Value = \"w\"\n",
        "    End With\n",
        "    MsgBox Range(\"B3\").Value\n",
        "    For Each c In Range(\"A1:A\" & i)\n",
        "        total = total + c.Value\n",
        "    Next\n",
        "    MsgBox total\n",
        "    Set r = ActiveSheet.Range(Cells(1, 1), Cells(i, 2))\n",
        "    MsgBox r.Address\n",
        "End Sub\n",
    ));
    assert_eq!(messages, vec!["$A$3", "w", "15", "$A$1:$B$3"]);
}

#[test]
fn computed_range_address_must_be_text() {
    let prog = parser::parse("Sub MySub()\n    Range(1).Value = 1\nEnd Sub\n").unwrap();
    let err = Vm::new().run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("expects an address string"), "{err}");
}

/// 3D spans follow the live tab order through sheet moves, inserts and
/// deletes, as in Excel: tabs Jan, Feb, Mar, Jun (A1 = 1, 2, 3, 4).
#[test]
fn three_d_references_track_tab_moves_inserts_and_deletes() {
    let mut vm = Vm::new();
    for (name, n) in [("Jan", 1), ("Feb", 2), ("Mar", 3), ("Jun", 4)] {
        vm.ensure_sheet(name);
        vm.write_rect(name, (1, 1), &[vec![Variant::Integer(n)]]);
    }
    vm.set_active_sheet("sheet1").unwrap();
    vm.set_cell_formula(1, 1, "=SUM(Jan:Mar!A1)").unwrap();
    let total = |vm: &mut Vm| {
        vm.recalculate_all().unwrap();
        vm.set_active_sheet("sheet1").unwrap();
        vm.get_cell(1, 1)
    };
    assert_eq!(total(&mut vm), Variant::Integer(6));
    // Tabs: Sheet1, Jan, Jun, Feb, Mar -> Jun joins the span.
    vm.move_sheet("Jun", 2).unwrap();
    assert_eq!(total(&mut vm), Variant::Integer(10));
    // Back to the end: Jun leaves it again.
    vm.move_sheet("Jun", 4).unwrap();
    assert_eq!(total(&mut vm), Variant::Integer(6));
    // A sheet inserted inside the span is summed.
    vm.ensure_sheet_at("Extra", Some(3));
    vm.write_rect("Extra", (1, 1), &[vec![Variant::Integer(100)]]);
    assert_eq!(total(&mut vm), Variant::Integer(106));
    // Deleting a sheet inside the span drops it.
    vm.delete_sheet("Feb").unwrap();
    assert_eq!(total(&mut vm), Variant::Integer(104));
}

#[test]
fn worksheets_by_variable_index_and_for_each_follow_tab_order() {
    let messages = messages_of(concat!(
        "Sub MySub()\n",
        "    Dim ws As Worksheet, i As Long\n",
        "    Worksheets.Add After:=Worksheets(1)\n",
        "    Sheets(\"Zeta\").Range(\"A1\").Value = \"z\"\n",
        "    For Each ws In Worksheets\n",
        "        MsgBox ws.Name\n",
        "    Next ws\n",
        "    For i = 1 To Worksheets.Count\n",
        "        Worksheets(i).Range(\"B\" & i).Value = i\n",
        "    Next i\n",
        "    Set ws = Worksheets(2)\n",
        "    MsgBox ws.Range(\"B2\").Value\n",
        "    With Worksheets(i - 1)\n",
        "        .Range(\"C1\").Value = \"last\"\n",
        "    End With\n",
        "    MsgBox Sheets(\"Ze\" & \"ta\").Range(\"C1\").Value\n",
        "    For Each ws In ThisWorkbook.Sheets\n",
        "        i = i + 1\n",
        "    Next\n",
        "    MsgBox i\n",
        "End Sub\n",
    ));
    assert_eq!(messages, vec!["sheet1", "Sheet2", "zeta", "2", "last", "7"]);
}

#[test]
fn range_find_and_find_next() {
    let messages = messages_of(concat!(
        "Sub MySub()\n",
        "    Range(\"A1\").Value = \"apple\"\n",
        "    Range(\"A3\").Value = \"Banana\"\n",
        "    Range(\"A5\").Value = \"pineapple\"\n",
        "    Range(\"B2\").Value = \"apple\"\n",
        "    Dim r As Range, first As String, n As Long\n",
        "    Set r = Range(\"A:A\").Find(\"apple\", LookAt:=xlWhole)\n",
        "    MsgBox r.Address\n",
        "    Set r = Columns(1).Find(What:=\"APPLE\")\n",
        "    MsgBox r.Address\n",
        "    Set r = Cells.Find(\"apple\", After:=Range(\"A5\"), SearchOrder:=xlByColumns)\n",
        "    MsgBox r.Address\n",
        "    Set r = Cells.Find(\"apple\", MatchCase:=True, SearchDirection:=xlPrevious)\n",
        "    MsgBox r.Address\n",
        "    Set r = Range(\"A1:B5\").Find(\"ban*\")\n",
        "    MsgBox r.Row\n",
        "    Set r = Cells.Find(\"banana\", MatchCase:=True)\n",
        "    If r Is Nothing Then MsgBox \"none\"\n",
        "    Set r = Range(\"A1:B5\").Find(\"apple\")\n",
        "    If Not r Is Nothing Then\n",
        "        first = r.Address\n",
        "        Do\n",
        "            n = n + 1\n",
        "            Set r = Range(\"A1:B5\").FindNext(r)\n",
        "        Loop While r.Address <> first\n",
        "    End If\n",
        "    MsgBox n\n",
        "End Sub\n",
    ));
    assert_eq!(
        messages,
        vec!["$A$1", "$A$5", "$B$2", "$A$5", "3", "none", "3"]
    );
}

#[test]
fn find_wildcards_follow_excel_rules() {
    let chars = |s: &str| s.chars().collect::<Vec<_>>();
    assert!(find_wildcard_match(&chars("abc"), &chars("a?c")));
    assert!(find_wildcard_match(&chars("abc"), &chars("*c")));
    assert!(!find_wildcard_match(&chars("abc"), &chars("a?")));
    assert!(find_wildcard_match(&chars("a*c"), &chars("a~*c")));
    assert!(!find_wildcard_match(&chars("abc"), &chars("a~*c")));
}

#[test]
fn numeric_sheet_index_selects_by_tab_position() {
    // Like Excel, a numeric index counts tabs left to right: sheet1 is
    // first, then alpha and beta in the order they were created.
    let vm = run(
        "Sub MySub()\n    Sheets(\"Alpha\").Cells(1,1).Value = 1\n    Sheets(\"Beta\").Cells(1,1).Value = 2\n    Worksheets(2).Cells(2,2).Value = 99\nEnd Sub\n",
    );
    assert_eq!(
        vm.get_sheet_cells("alpha")
            .and_then(|s| s.get(&(2, 2)))
            .map(|c| c.value.clone()),
        Some(Variant::Integer(99))
    );
}

#[test]
fn numeric_sheet_index_out_of_range_is_a_hard_error_even_without_strict_mode() {
    // Numeric indexing is new in B6a — there's no pre-B6a lenient
    // behavior to preserve for it, so it's always a hard error.
    let prog =
        parser::parse("Sub MySub()\n    x = Worksheets(99).Cells(1,1).Value\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Sheet index 99 not found");
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::WorksheetNotFound(e)) => assert_eq!(e.requested, "99"),
        other => panic!("expected WorksheetNotFound, got {:?}", other),
    }
}

#[test]
fn workbooks_qualified_sheet_access_matches_the_loaded_workbook_by_name() {
    let out_path = std::env::temp_dir().join("elixcee_vm_workbooks_match_test.xlsx");
    crate::save_workbook(&Vm::new(), out_path.to_str().unwrap()).unwrap();
    let file_name = std::path::Path::new(&out_path)
        .file_name()
        .unwrap()
        .to_str()
        .unwrap()
        .to_string();

    let src = format!(
        "Sub MySub()\n    Workbooks(\"{}\").Worksheets(\"Sheet1\").Cells(1,1).Value = 7\nEnd Sub\n",
        file_name
    );
    let prog = parser::parse(&src).unwrap();
    let mut vm = Vm::new();
    vm.load_workbook_file(out_path.to_str().unwrap()).unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .and_then(|s| s.get(&(1, 1)))
            .map(|c| c.value.clone()),
        Some(Variant::Integer(7))
    );
}

#[test]
fn workbooks_qualified_sheet_access_reports_a_mismatch_unconditionally() {
    // A workbook mismatch is always a hard error — not gated behind
    // strict_resolution, since Workbooks(...) is a brand-new B6a
    // construct with no pre-B6a lenient behavior to preserve.
    let out_path = std::env::temp_dir().join("elixcee_vm_workbooks_mismatch_test.xlsx");
    crate::save_workbook(&Vm::new(), out_path.to_str().unwrap()).unwrap();

    let prog = parser::parse(
        "Sub MySub()\n    Workbooks(\"other.xlsx\").Worksheets(1).Cells(1,1).Value = 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.load_workbook_file(out_path.to_str().unwrap()).unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Workbook 'other.xlsx' not found");
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::WorkbookNotFound(e)) => {
            assert_eq!(e.requested, "other.xlsx");
            assert!(!e.available.is_empty());
        }
        other => panic!("expected WorkbookNotFound, got {:?}", other),
    }
}

#[test]
fn array_out_of_bounds_evidence_reports_zero_based_bounds() {
    let prog = parser::parse("Sub MySub()\n    Dim arr(3)\n    arr(9) = 1\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Subscript out of range");
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::ArrayIndexOutOfBounds {
            name,
            index,
            lower,
            upper,
        }) => {
            assert_eq!(name, "arr");
            assert_eq!(index, 9);
            assert_eq!(lower, 0);
            assert_eq!(upper, 3);
        }
        other => panic!("expected ArrayIndexOutOfBounds, got {:?}", other),
    }
}

#[test]
fn last_resolution_failure_does_not_leak_across_separate_run_sub_calls() {
    let bad = parser::parse("Sub Bad()\n    Dim arr(1)\n    arr(9) = 1\nEnd Sub\n").unwrap();
    let good = parser::parse("Sub Good()\n    x = 1\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    assert!(vm.run_sub(&bad, "bad").is_err());
    assert!(vm.take_resolution_failure().is_some());
    vm.run_sub(&good, "good").unwrap();
    assert!(
        vm.take_resolution_failure().is_none(),
        "stale evidence from a prior failed run must not leak into a later successful run"
    );
}

#[test]
fn levenshtein_distance_matches_hand_counted_edits() {
    assert_eq!(levenshtein("", ""), 0);
    assert_eq!(levenshtein("abc", "abc"), 0);
    assert_eq!(levenshtein("abc", "abd"), 1);
    assert_eq!(levenshtein("kitten", "sitting"), 3);
    assert_eq!(levenshtein("売上2025", "売上2026"), 1);
}

#[test]
fn closest_match_suggests_only_within_a_bounded_distance() {
    let candidates = vec![
        "Sales2026".to_string(),
        "Summary".to_string(),
        "Input".to_string(),
    ];
    assert_eq!(
        closest_match("Sales2025", &candidates),
        Some("Sales2026".to_string())
    );
    // Nothing here is meaningfully close to "ZzzUnrelated" — no suggestion.
    assert_eq!(closest_match("ZzzUnrelated", &candidates), None);
}

#[test]
fn test_sheet_names() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Alpha\").Cells(1,1).Value = 1\n    Sheets(\"Beta\").Cells(1,1).Value = 2\nEnd Sub\n",
    );
    let names = vm.sheet_names();
    assert!(names.contains(&"alpha".to_string()));
    assert!(names.contains(&"beta".to_string()));
    assert!(names.contains(&"sheet1".to_string())); // default
}

// ── Rows.Count / Columns.Count ────────────────────────────────────────────

#[test]
fn test_rows_count() {
    let vm = run("Sub MySub()\n    x = Rows.Count\n    y = Columns.Count\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(1_048_576));
    assert_eq!(vm.variables["y"], Variant::Integer(16_384));
}

// ── Cells.End ─────────────────────────────────────────────────────────────

#[test]
fn test_cells_end_row_up() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = 20\n    Cells(3,1).Value = 30\n    lastRow = Cells(Rows.Count,1).End(xlUp).Row\nEnd Sub\n",
    );
    assert_eq!(vm.variables["lastrow"], Variant::Integer(3));
}

#[test]
fn test_cells_end_col_left() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = \"a\"\n    Cells(1,2).Value = \"b\"\n    Cells(1,3).Value = \"c\"\n    lastCol = Cells(1,Columns.Count).End(xlToLeft).Column\nEnd Sub\n",
    );
    assert_eq!(vm.variables["lastcol"], Variant::Integer(3));
}

// ── Named ranges ──────────────────────────────────────────────────────────

#[test]
fn test_named_range_write_read() {
    // Define a named range and use it for write / read
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"A1:A3\").Name = \"MyData\"\n",
        "    Range(\"MyData\").Value = 99\n",
        "    x = Range(\"MyData\").Value\n",
        "End Sub\n",
    ));
    // All three cells should be 99
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(99));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(99));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(99));
    // The range name is registered
    assert_eq!(vm.named_ranges.get("mydata"), Some(&"A1:A3".to_string()));
}

#[test]
fn test_named_range_for_each() {
    // Named range works in For Each iteration
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Cells(1,1).Value = 10\n",
        "    Cells(2,1).Value = 20\n",
        "    Range(\"A1:A2\").Name = \"Items\"\n",
        "    s = 0\n",
        "    For Each item In Range(\"Items\")\n",
        "        s = s + item\n",
        "    Next item\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["s"], Variant::Integer(30));
}

// ── User-defined types (Type...End Type) ─────────────────────────────────

#[test]
fn test_type_def_basic() {
    let vm = run(concat!(
        "Type Person\n",
        "    Name As String\n",
        "    Age As Integer\n",
        "    Score As Double\n",
        "End Type\n",
        "\n",
        "Sub MySub()\n",
        "    Dim p As Person\n",
        "    p.Name = \"Alice\"\n",
        "    p.Age = 30\n",
        "    p.Score = 9.5\n",
        "    x = p.Name\n",
        "    y = p.Age\n",
        "    z = p.Score\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["x"], Variant::Str("Alice".into()));
    assert_eq!(vm.variables["y"], Variant::Integer(30));
    assert_eq!(vm.variables["z"], Variant::Float(9.5));
}

#[test]
fn test_module_qualified_udt_resolution() {
    let program = parser::parse(concat!(
        "Attribute VB_Name = \"Types\"\n",
        "Type Point\n",
        "    X As Integer\n",
        "End Type\n",
        "Sub MySub()\n",
        "    Dim p As Types.Point\n",
        "    p.X = 7\n",
        "    result = p.X\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "MySub").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(7));
}

#[test]
fn test_module_qualified_udt_resolution_across_modules() {
    let types = parser::parse(concat!(
        "Attribute VB_Name = \"Types\"\n",
        "Type Point\n",
        "    X As Integer\n",
        "End Type\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Attribute VB_Name = \"MainModule\"\n",
        "Sub Main()\n",
        "    Dim p As Types.Point\n",
        "    p.X = 9\n",
        "    result = p.X\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[
            ("Types".to_string(), types),
            ("MainModule".to_string(), main),
        ],
        "Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(9));
}

#[test]
fn test_dim_multi_declarator_end_to_end() {
    // `Dim a As Integer, b As Person` — a comma-separated multi-declarator
    // Dim mixing a built-in type with a user-defined type. Previously
    // unparseable (see CHANGELOG.md's Known limitations / ROADMAP.md):
    // `b As Person` returned early from `parse_dim` without consuming
    // the rest of the line, so `eat_eol()` hit the trailing comma and
    // failed the whole macro at parse time.
    let vm = run(concat!(
        "Type Person\n",
        "    Name As String\n",
        "End Type\n",
        "\n",
        "Sub MySub()\n",
        "    Dim a As Integer, b As Person\n",
        "    a = 7\n",
        "    b.Name = \"Alice\"\n",
        "    x = a\n",
        "    y = b.Name\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["x"], Variant::Integer(7));
    assert_eq!(vm.variables["y"], Variant::Str("Alice".into()));
}

#[test]
fn test_type_def_default_values() {
    // Dim p As Person initializes all fields to type-appropriate defaults
    let vm = run(concat!(
        "Type Point\n",
        "    X As Integer\n",
        "    Y As Integer\n",
        "    Label As String\n",
        "    Active As Boolean\n",
        "End Type\n",
        "\n",
        "Sub MySub()\n",
        "    Dim p As Point\n",
        "    xi = p.X\n",
        "    yi = p.Y\n",
        "    lbl = p.Label\n",
        "    act = p.Active\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["xi"], Variant::Integer(0));
    assert_eq!(vm.variables["yi"], Variant::Integer(0));
    assert_eq!(vm.variables["lbl"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["act"], Variant::Boolean(false));
}

#[test]
fn test_type_def_in_loop() {
    // Using a UDT in a loop
    let vm = run(concat!(
        "Type Item\n",
        "    Value As Integer\n",
        "End Type\n",
        "\n",
        "Sub MySub()\n",
        "    Dim it As Item\n",
        "    total = 0\n",
        "    For i = 1 To 3\n",
        "        it.Value = i * 10\n",
        "        total = total + it.Value\n",
        "    Next i\n",
        "End Sub\n",
    ));
    // total = 10 + 20 + 30 = 60
    assert_eq!(vm.variables["total"], Variant::Integer(60));
}

#[test]
fn test_public_type_def() {
    // Public Type should work the same as Type
    let vm = run(concat!(
        "Public Type Rect\n",
        "    Width As Integer\n",
        "    Height As Integer\n",
        "End Type\n",
        "\n",
        "Sub MySub()\n",
        "    Dim r As Rect\n",
        "    r.Width = 4\n",
        "    r.Height = 5\n",
        "    area = r.Width * r.Height\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["area"], Variant::Integer(20));
}

// ── Advanced UDT: nested types, array of UDT, With p ─────────────────────

#[test]
fn test_nested_type() {
    let vm = run(concat!(
        "Type Address\n    Street As String\n    City As String\nEnd Type\n",
        "Type Person\n    Name As String\n    Addr As Address\nEnd Type\n",
        "Sub MySub()\n",
        "    Dim p As Person\n",
        "    p.Name = \"Alice\"\n",
        "    p.Addr.Street = \"123 Main St\"\n",
        "    p.Addr.City = \"Springfield\"\n",
        "    n = p.Name\n",
        "    s = p.Addr.Street\n",
        "    c = p.Addr.City\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Str("Alice".into()));
    assert_eq!(vm.variables["s"], Variant::Str("123 Main St".into()));
    assert_eq!(vm.variables["c"], Variant::Str("Springfield".into()));
}

#[test]
fn test_nested_type_default_values() {
    let vm = run(concat!(
        "Type Inner\n    X As Integer\n    Y As Integer\nEnd Type\n",
        "Type Outer\n    Val As String\n    Pt As Inner\nEnd Type\n",
        "Sub MySub()\n",
        "    Dim o As Outer\n",
        "    s = o.Val\n",  // default "" for String
        "    x = o.Pt.X\n", // default 0 for nested Integer
        "    y = o.Pt.Y\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["s"], Variant::Str(String::new().into()));
    assert_eq!(vm.variables["x"], Variant::Integer(0));
    assert_eq!(vm.variables["y"], Variant::Integer(0));
}

#[test]
fn test_dim_array_of_udt() {
    let vm = run(concat!(
        "Type Item\n    Value As Integer\n    Label As String\nEnd Type\n",
        "Sub MySub()\n",
        "    Dim items(3) As Item\n",
        "    items(1).Value = 10\n",
        "    items(2).Value = 20\n",
        "    items(1).Label = \"first\"\n",
        "    a = items(1).Value\n",
        "    b = items(2).Value\n",
        "    c = items(1).Label\n",
        "    d = items(0).Value\n", // default 0
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(10));
    assert_eq!(vm.variables["b"], Variant::Integer(20));
    assert_eq!(vm.variables["c"], Variant::Str("first".into()));
    assert_eq!(vm.variables["d"], Variant::Integer(0));
}

#[test]
fn test_with_record_block() {
    let vm = run(concat!(
        "Type Point\n    X As Integer\n    Y As Integer\nEnd Type\n",
        "Sub MySub()\n",
        "    Dim p As Point\n",
        "    With p\n",
        "        .X = 5\n",
        "        .Y = 10\n",
        "        total = .X + .Y\n",
        "    End With\n",
        "    rx = p.X\n",
        "    ry = p.Y\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["rx"], Variant::Integer(5));
    assert_eq!(vm.variables["ry"], Variant::Integer(10));
    assert_eq!(vm.variables["total"], Variant::Integer(15));
}

#[test]
fn test_with_nested_field() {
    let vm = run(concat!(
        "Type Inner\n    V As Integer\nEnd Type\n",
        "Type Outer\n    A As Inner\n    B As Integer\nEnd Type\n",
        "Sub MySub()\n",
        "    Dim o As Outer\n",
        "    With o\n",
        "        .A.V = 42\n",
        "        .B = 7\n",
        "    End With\n",
        "    x = o.A.V\n",
        "    y = o.B\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["x"], Variant::Integer(42));
    assert_eq!(vm.variables["y"], Variant::Integer(7));
}

// ── Bug-fix regression tests ──────────────────────────────────────────────

#[test]
fn test_instr_empty_needle() {
    // InStr(s, "") should return 1 (VBA spec), not panic
    let vm = run("Sub MySub()\n    x = InStr(\"hello\", \"\")\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(1));
}

#[test]
fn test_instr_start_beyond_length() {
    // InStr(10, "hello", "x") should return 0, not panic
    let vm = run("Sub MySub()\n    x = InStr(10, \"hello\", \"x\")\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(0));
}

#[test]
fn test_vba_cmp_strings() {
    // String comparison: "a" < "b" should be true, not an error
    let vm = run(concat!(
        "Sub MySub()\n",
        "    If \"apple\" < \"banana\" Then\n",
        "        result = 1\n",
        "    Else\n",
        "        result = 0\n",
        "    End If\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(1));
}

#[test]
fn end_queries_see_cells_written_after_an_earlier_query() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );
    assert_eq!(vm.last_nonempty_row(1, 1_048_576), 1);
    vm.cells_mut().insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(50),
        },
    );
    assert_eq!(vm.last_nonempty_row(1, 1_048_576), 5);
}

// ── Nested For / If ───────────────────────────────────────────────────────

#[test]
fn test_nested_for_if() {
    // Sum values > 3 in range 1..5: 4 + 5 = 9
    let vm = run(
        "Sub MySub()\n    s = 0\n    For i = 1 To 5\n        If i > 3 Then\n            s = s + i\n        End If\n    Next i\nEnd Sub\n",
    );
    assert_eq!(vm.variables["s"], Variant::Integer(9));
}

// ── skipped (unmodeled) statements ────────────────────────────────────────

const SKIP_SRC: &str = "Sub Main()\n    Range(\"A1\").Value = 1\n    For i = 1 To 3\n        Beep\n    Next\n    Range(\"A1:B2\").Comment.Visible = True\n    Range(\"A2\").Value = 2\nEnd Sub\n";

#[test]
fn range_variable_property_writes_apply_or_are_reported() {
    let src = "Sub Main()
    Dim r As Range
    Set r = Range(\"A1\")
    r.Value = 1.25
    r.NumberFormat = \"0.0\"
    r.Comment.Visible = True
    With r
        .Locked = True
    End With
End Sub
";
    let prog = parser::parse(src).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "Main").unwrap();
    let reasons: Vec<_> = vm
        .skipped_statements()
        .iter()
        .map(|s| s.reason.clone())
        .collect();
    assert_eq!(
        reasons,
        vec![
            "Range property 'comment.visible' is not implemented".to_string(),
            "Range property 'locked' is not implemented".to_string(),
        ]
    );
    let prog =
        parser::parse("Sub T()\n    Range(\"B1\").Value = Range(\"A1\").Text\nEnd Sub\n").unwrap();
    vm.run_sub(&prog, "T").unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Str("1.3".into()));
}

#[test]
fn range_value_spreads_vba_arrays_like_excel() {
    let src = "Sub Main()
    Dim a(1 To 2, 1 To 2)
    a(1, 1) = 1: a(1, 2) = 2: a(2, 1) = 3: a(2, 2) = 4
    Range(\"A1:C3\").Value = a
    Dim r As Range
    Set r = Range(\"E1:F2\")
    r.Value = Array(\"x\", 7)
End Sub
";
    let prog = parser::parse(src).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 3), Variant::Error(ExcelError::NA));
    assert_eq!(vm.get_cell(3, 1), Variant::Error(ExcelError::NA));
    for row in 1..=2 {
        assert_eq!(vm.get_cell(row, 5), Variant::Str("x".into()));
        assert_eq!(vm.get_cell(row, 6), Variant::Integer(7));
    }
    let nested =
        parser::parse("Sub Main()\n    Range(\"A1:B1\").Value = Array(Array(1), 2)\nEnd Sub\n")
            .unwrap();
    assert!(vm.run_sub(&nested, "Main").is_err());
}

#[test]
fn skipped_statements_are_recorded_with_counts_and_spans() {
    let prog = parser::parse(SKIP_SRC).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "Main").unwrap();
    let skipped = vm.skipped_statements();
    assert_eq!(skipped.len(), 2, "{skipped:?}");
    assert!(skipped[0].reason.contains("beep"), "{skipped:?}");
    assert_eq!(skipped[0].count, 3);
    assert!(skipped[0].span.is_some());
    assert!(skipped[1].reason.contains("comment"), "{skipped:?}");
    assert_eq!(skipped[1].count, 1);
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));

    // A clean run clears the list.
    let clean = parser::parse("Sub Main()\n    x = 1\nEnd Sub\n").unwrap();
    vm.run_sub(&clean, "Main").unwrap();
    assert!(vm.skipped_statements().is_empty());
    assert_eq!(vm.skipped_overflow(), 0);
}

#[test]
fn fail_on_unsupported_stops_at_the_first_skip_and_ignores_handlers() {
    let prog = parser::parse(SKIP_SRC).unwrap();
    let mut vm = Vm::new();
    vm.fail_on_unsupported = true;
    let err = vm.run_sub(&prog, "Main").unwrap_err();
    assert!(err.starts_with(UNSUPPORTED_PREFIX), "{err}");
    assert_eq!(
        vm.take_runtime_failure(),
        Some(RuntimeFailureKind::UnsupportedConstruct)
    );
    assert_eq!(vm.get_cell(2, 1), Variant::Empty);

    for handler in ["On Error Resume Next", "On Error GoTo H"] {
        let src = format!(
            "Sub Main()\n    {handler}\n    Beep\n    Range(\"A1\").Value = 1\n    Exit Sub\nH:\n    Range(\"A2\").Value = 2\nEnd Sub\n"
        );
        let prog = parser::parse(&src).unwrap();
        let mut vm = Vm::new();
        vm.fail_on_unsupported = true;
        let err = vm.run_sub(&prog, "Main").unwrap_err();
        assert!(err.starts_with(UNSUPPORTED_PREFIX), "{handler}: {err}");
        assert_eq!(vm.get_cell(1, 1), Variant::Empty, "{handler}");
        assert_eq!(vm.get_cell(2, 1), Variant::Empty, "{handler}");
    }
}

#[test]
fn blocked_external_effects_still_win_over_skipping() {
    let prog = parser::parse("Sub Main()\n    Shell \"calc.exe\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "Main").unwrap_err();
    assert!(err.starts_with("SECURITY:"), "{err}");
    assert!(vm.skipped_statements().is_empty());
}

#[test]
fn skipped_statement_list_is_bounded() {
    let mut src = String::from("Sub Main()\n");
    for _ in 0..(MAX_SKIPPED_STATEMENTS + 5) {
        src.push_str("    Beep\n");
    }
    src.push_str("End Sub\n");
    let prog = parser::parse(&src).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "Main").unwrap();
    assert_eq!(vm.skipped_statements().len(), MAX_SKIPPED_STATEMENTS);
    assert_eq!(vm.skipped_overflow(), 5);
}

// ── msgbox_log lifecycle ───────────────────────────────────────────────────

#[test]
fn test_msgbox_log_does_not_leak_across_runs() {
    let prog1 = parser::parse("Sub First()\n    MsgBox \"from first\"\nEnd Sub\n").unwrap();
    let prog2 = parser::parse("Sub Second()\n    MsgBox \"from second\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();

    vm.run_sub(&prog1, "First").unwrap();
    assert_eq!(vm.take_messages(), vec!["from first".to_string()]);

    // Reusing the same Vm for a second run must not carry over the first
    // run's messages, even if take_messages() wasn't called in between.
    vm.run_sub(&prog2, "Second").unwrap();
    assert_eq!(vm.take_messages(), vec!["from second".to_string()]);
}

#[test]
fn test_msgbox_log_survives_a_later_runtime_error() {
    let prog = parser::parse(
        "Sub MySub()\n    MsgBox \"seen before failure\"\n    x = totla + 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let result = vm.run_sub(&prog, "MySub");
    assert!(
        result.is_err(),
        "expected the undefined-variable error to propagate"
    );
    assert_eq!(vm.take_messages(), vec!["seen before failure".to_string()]);
}

#[test]
fn opt_in_trace_is_bounded_and_redaction_safe() {
    let prog =
        parser::parse("Sub MySub()\n    Range(\"A1\").Value = \"secret\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.enable_trace("job-7", "sha256:abc", 3);
    vm.run_sub(&prog, "MySub").unwrap();
    let trace = vm.take_trace();
    assert_eq!(trace.len(), 4); // three records plus one truncation marker
    assert_eq!(trace[0].execution_id, "job-7");
    assert_eq!(trace[0].source_hash, "sha256:abc");
    assert!(trace.iter().any(|event| event.kind == "cell_change"));
    assert!(trace.iter().any(|event| event.kind == "truncated"));
    assert!(trace.iter().all(|event| event.detail != "secret"));

    // A byte budget stops the trace even when few events were recorded.
    vm.enable_trace_with_limits("job-8", "sha256:def", 100, 1);
    vm.trace_phase("load", "phase one");
    vm.trace_phase("save", "phase two");
    let trace = vm.take_trace();
    assert!(trace.len() <= 2, "{trace:?}");
    assert!(trace.iter().all(|event| event.execution_id == "job-8"));
    vm.enable_trace_with_limits("job-9", "sha256:0", 100, 1 << 20);
    vm.trace_phase("load", "ok");
    assert_eq!(vm.take_trace().len(), 1);
    vm.disable_trace();
    vm.trace_phase("load", "off");
    assert!(vm.take_trace().is_empty());
}

#[test]
fn test_msgbox_blocked_is_recorded_before_failing() {
    let prog = parser::parse("Sub MySub()\n    MsgBox \"blocked\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.error_on_msgbox = true;
    let result = vm.run_sub(&prog, "MySub");
    assert!(
        result.is_err(),
        "MsgBox must still fail when error_on_msgbox is set"
    );
    // Spec: messages reflects every MsgBox the macro attempted to show,
    // even ones that are then treated as a blocking error.
    assert_eq!(vm.take_messages(), vec!["blocked".to_string()]);
    assert_eq!(
        vm.take_runtime_failure(),
        Some(RuntimeFailureKind::MsgBoxBlocked)
    );
}

#[test]
fn test_take_messages_drains_the_log() {
    let prog = parser::parse("Sub MySub()\n    MsgBox \"once\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "MySub").unwrap();
    assert_eq!(vm.take_messages(), vec!["once".to_string()]);
    // A second drain with no new MsgBox calls must come back empty.
    assert!(vm.take_messages().is_empty());
}

#[test]
fn test_debug_print_is_captured_separately_from_msgbox() {
    let prog = parser::parse(
        "Sub MySub()\n    x = 7\n    Debug.Print \"value\", x\n    MsgBox \"shown\"\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "MySub").unwrap();
    assert_eq!(vm.take_debug_output(), vec!["value\t7".to_string()]);
    assert_eq!(vm.take_messages(), vec!["shown".to_string()]);
}

#[test]
fn test_debug_output_does_not_leak_across_runs() {
    let first = parser::parse("Sub First()\n    Debug.Print \"first\"\nEnd Sub\n").unwrap();
    let second = parser::parse("Sub Second()\n    Debug.Print \"second\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&first, "First").unwrap();
    vm.run_sub(&second, "Second").unwrap();
    assert_eq!(vm.take_debug_output(), vec!["second".to_string()]);
}

#[test]
fn debug_assert_defaults_to_headless_ignore_policy() {
    let vm = run("Sub MySub()\n\
             Debug.Assert False\n\
             result = 7\n\
             End Sub\n");
    assert_eq!(vm.variables["result"], Variant::Integer(7));
}

#[test]
fn debug_assert_error_policy_surfaces_a_runtime_failure() {
    let program = parser::parse(
        "Sub MySub()\n\
             Debug.Assert False\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.debug_assert_policy = DebugAssertPolicy::Error;
    assert_eq!(
        vm.run_sub(&program, "MySub"),
        Err("Debug.Assert failed".into())
    );
}

// ── Dim registers a real Empty-valued variable ──────────────────────────

#[test]
fn test_dim_without_type_registers_an_empty_variable() {
    // Dim x used to be a complete no-op — the variable name was never
    // recorded at all, so IsEmpty(x)/x + 5 hit "Undefined variable"
    // instead of real VBA's Empty. Found by compat/vba-semantics/, a
    // new value-correctness suite, on its very first run.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim x\n",
        "    a = IsEmpty(x)\n",
        "    b = x + 5\n",
        "    x = 10\n",
        "    c = IsEmpty(x)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Integer(5));
    assert_eq!(vm.variables["c"], Variant::Boolean(false));
}

#[test]
fn test_dim_as_builtin_type_registers_the_type_default() {
    let vm = run("Sub MySub()\n    Dim x As Integer\n    a = IsEmpty(x)\n    b = x\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(false));
    assert_eq!(vm.variables["b"], Variant::Integer(0));
}

#[test]
fn test_dim_multi_declarator_registers_every_bare_name() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim x As Integer, y\n",
        "    a = IsEmpty(x)\n",
        "    b = IsEmpty(y)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Boolean(false));
    assert_eq!(vm.variables["b"], Variant::Boolean(true));
}

#[test]
fn test_dim_does_not_reset_an_already_assigned_variable_if_rerun() {
    // Dim is a declaration, not a runtime reset -- if the statement
    // somehow re-executes (a loop containing a Dim, unusual but legal
    // VBA), an already-assigned value must survive.
    let vm = run(concat!(
        "Sub MySub()\n",
        "    For i = 1 To 2\n",
        "        Dim x\n",
        "        If i = 1 Then x = 42\n",
        "    Next i\n",
        "    a = x\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["a"], Variant::Integer(42));
}

// ── Stmt::Unsupported executes as a true no-op ──────────────────────────

#[test]
fn test_unsupported_stmt_is_a_true_noop() {
    // Range("A1").NumberFormat isn't a recognized Range property, so it
    // parses to Stmt::Unsupported — confirm it doesn't error and later
    // statements still run normally, exactly like Stmt::Dim.
    let vm = run("Sub MySub()\n    Range(\"A1\").NumberFormat = \"0.00\"\n    x = 3\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(3));
}

// ── is_known_builtin_function ───────────────────────────────────────────

#[test]
fn known_builtin_vba_functions_are_recognized() {
    assert!(is_known_builtin_function("len"));
    assert!(is_known_builtin_function("iif"));
    assert!(is_known_builtin_function("range"));
}

#[test]
fn known_worksheet_functions_are_recognized_via_wsf_prefix() {
    assert!(is_known_builtin_function("wsf_sum"));
    assert!(is_known_builtin_function("wsf_countif"));
}

#[test]
fn unknown_names_are_not_recognized() {
    assert!(!is_known_builtin_function("totallyfake"));
    assert!(!is_known_builtin_function("wsf_totallyfake"));
}

// ── run_sub_multi (Milestone B2) ────────────────────────────────────────

fn module(name: &str, src: &str) -> (String, Program) {
    (name.to_string(), parser::parse(src).unwrap())
}

#[test]
fn run_sub_multi_single_module_behaves_like_run_sub() {
    let modules = vec![module("module1", "Sub Main()\n    x = 42\nEnd Sub\n")];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

#[test]
fn run_sub_multi_with_events_dispatches_unique_workbook_open_first() {
    let modules = vec![
        module(
            "thisworkbook",
            "Sub Workbook_Open()\n    Cells(1,1).Value = 3\nEnd Sub\n",
        ),
        module(
            "module1",
            "Sub Main()\n    Cells(1,2).Value = Cells(1,1).Value + 4\nEnd Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi_with_events(&modules, "module1.Main")
        .unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(7));
}

#[test]
fn run_sub_multi_with_events_rejects_duplicate_workbook_open() {
    let modules = vec![
        module("thisworkbook", "Sub Workbook_Open()\nEnd Sub\n"),
        module("module1", "Sub Workbook_Open()\nEnd Sub\n"),
    ];
    let mut vm = Vm::new();
    let err = vm
        .run_sub_multi_with_events(&modules, "module1.Workbook_Open")
        .unwrap_err();
    assert!(err.contains("duplicate Workbook_Open"), "{err:?}");
}

#[test]
fn run_sub_multi_with_events_auto_dispatches_unique_change_handler() {
    let modules = vec![
        module(
            "module1",
            "Sub Main()\n    Range(\"A1:B1\").Value = 7\nEnd Sub\n",
        ),
        module(
            "sheet1",
            "Sub Worksheet_Change(Target As Range)\n    If Target.Columns.Count = 2 Then\n        Cells(1,3).Value = Target.Columns.Count\n    End If\nEnd Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi_with_events(&modules, "module1.Main")
        .unwrap();
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(2));
}

#[test]
fn run_sub_multi_with_events_selects_change_handler_named_for_active_sheet() {
    let modules = vec![
        module(
            "module1",
            r#"Sub Main()
    Range("A1").Value = 7
End Sub
"#,
        ),
        module(
            "Sheet1",
            r#"Sub Worksheet_Change(Target As Range)
    If Target.Address = "$A$1" Then Cells(1,3).Value = Target.Value
End Sub
"#,
        ),
        module(
            "Sheet2",
            r#"Sub Worksheet_Change(Target As Range)
    Cells(1,4).Value = Target.Value
End Sub
"#,
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi_with_events(&modules, "module1.Main")
        .unwrap();
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 4), Variant::Empty);
}

#[test]
fn run_sub_multi_with_events_selects_change_handler_by_sheet_code_name() {
    let modules = vec![
        module(
            "SheetModule",
            "Sub Worksheet_Change(Target As Range)\n    If Target.Address = \"$A$1\" Then Cells(1,3).Value = 9\nEnd Sub\n",
        ),
        module(
            "OtherModule",
            "Sub Main()\n    Cells(1,1).Value = 1\nEnd Sub\nSub Worksheet_Change(Target As Range)\n    Cells(1,4).Value = 8\nEnd Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.ensure_sheet("Input");
    vm.set_active_sheet("Input").unwrap();
    vm.xl
        .sheet_code_names
        .insert("input".to_string(), "SheetModule".to_string());
    vm.run_sub_multi_with_events(&modules, "OtherModule.Main")
        .unwrap();
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(9));
    assert_eq!(vm.get_cell(1, 4), Variant::Empty);
}

#[test]
fn run_sub_with_events_drains_bounded_worksheet_change_chain() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"A1\").Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    If Target.Value = 7 Then\n        Range(\"B1\").Value = 8\n    End If\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
}

#[test]
fn run_sub_with_events_rejects_an_unbounded_worksheet_change_chain() {
    let program = parser::parse(
            "Sub Main()\n    Range(\"A1\").Value = 7\nEnd Sub\n\n\
             Sub Worksheet_Change(Target As Range)\n    Range(\"B1\").Value = Target.Value\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    let error = vm.run_sub_with_events(&program, "Main").unwrap_err();
    assert!(
        error.contains("event chain exceeded 64 dispatches"),
        "{error:?}"
    );
}

#[test]
fn run_sub_multi_resolves_unique_bare_name_across_modules() {
    let modules = vec![
        module(
            "module1",
            "Sub Helper()\n    Cells(1, 1).Value = 1\nEnd Sub\n",
        ),
        module(
            "module2",
            "Sub Main()\n    Call Helper()\n    x = 42\nEnd Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["x"], Variant::Integer(42));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

#[test]
fn run_sub_multi_resolves_qualified_entrypoint() {
    // Qualification works even without a collision forcing it — useful
    // for explicit scripting even when the bare name would resolve
    // fine on its own. (Disambiguating a *genuine* same-name collision
    // via qualification is not supported: the flat cross-module merge
    // used for in-body calls can't safely coexist with it, so any
    // collision is rejected at load regardless of qualification — see
    // `run_sub_multi_rejects_a_genuine_sub_collision_before_executing_anything`.)
    let modules = vec![
        module("module1", "Sub Other()\n    x = 1\nEnd Sub\n"),
        module("module2", "Sub Main()\n    x = 2\nEnd Sub\n"),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Module2.Main").unwrap();
    assert_eq!(vm.variables["x"], Variant::Integer(2));
}

#[test]
fn run_sub_multi_rejects_a_genuine_sub_collision_before_executing_anything() {
    let modules = vec![
        module("module1", "Sub Main()\n    x = 1\nEnd Sub\n"),
        module("module2", "Sub Main()\n    x = 2\nEnd Sub\n"),
    ];
    let mut vm = Vm::new();
    let err = vm.run_sub_multi(&modules, "Main").unwrap_err();
    assert!(err.contains("duplicate Sub 'main'"), "{:?}", err);
    assert!(
        !vm.variables.contains_key("x"),
        "no execution should have happened"
    );
}

#[test]
fn run_sub_multi_rejects_a_genuine_func_collision() {
    let modules = vec![
        module(
            "module1",
            "Function Foo()\n    Foo = 1\nEnd Function\nSub Main()\n    x = 1\nEnd Sub\n",
        ),
        module("module2", "Function Foo()\n    Foo = 2\nEnd Function\n"),
    ];
    let mut vm = Vm::new();
    let err = vm.run_sub_multi(&modules, "Module1.Main").unwrap_err();
    assert!(err.contains("duplicate Function 'foo'"), "{:?}", err);
}

#[test]
fn run_sub_multi_resolves_bare_udts_in_their_own_module_scope() {
    let modules = vec![
        module(
            "module1",
            "Type Point\n    X As Long\nEnd Type\nSub Main()\n    Dim p As Point\n    p.X = 11\n    x = p.X\nEnd Sub\n",
        ),
        module(
            "module2",
            "Type point\n    Y As Long\nEnd Type\nSub Other()\n    Dim p As point\n    p.Y = 22\n    y = p.Y\nEnd Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Module1.Main").unwrap();
    assert_eq!(vm.variables["x"], Variant::Integer(11));
    vm.run_sub_multi(&modules, "Module2.Other").unwrap();
    assert_eq!(vm.variables["y"], Variant::Integer(22));
}

#[test]
fn run_sub_multi_entrypoint_not_found() {
    let modules = vec![module("module1", "Sub Main()\n    x = 1\nEnd Sub\n")];
    let mut vm = Vm::new();
    let err = vm.run_sub_multi(&modules, "Bogus").unwrap_err();
    assert!(err.contains("not found"), "{:?}", err);
}

// ── Milestone B5a: parse_sheet_range_addr / load_workbook_file / deadline ──

#[test]
fn parse_sheet_range_addr_with_sheet_prefix() {
    let (sheet, from, to) = parse_sheet_range_addr("Input!B2:B10", "sheet1").unwrap();
    assert_eq!(sheet, "input");
    assert_eq!(from, (2, 2));
    assert_eq!(to, (10, 2));
}

#[test]
fn parse_sheet_range_addr_without_sheet_prefix_uses_active_sheet() {
    let (sheet, from, to) = parse_sheet_range_addr("A1:B3", "sheet1").unwrap();
    assert_eq!(sheet, "sheet1");
    assert_eq!(from, (1, 1));
    assert_eq!(to, (3, 2));
}

#[test]
fn parse_sheet_range_addr_rejects_invalid_range() {
    assert!(parse_sheet_range_addr("Input!not_a_range", "sheet1").is_none());
}

#[test]
fn list_based_load_matches_map_based_populate_on_repository_workbooks() {
    // `load_workbook_file` takes the reader's cell lists; the older path
    // populated from `WorkbookSheet::cells` maps. Both must give the same
    // cells, formulas and sheet order.
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
    let mut checked = 0;
    for dir in [
        "compat/corpus/workbooks",
        "tests/fixtures/e2e",
        "compat/oracle-excel-com/fixtures/pristine",
    ] {
        for entry in std::fs::read_dir(root.join(dir)).unwrap() {
            let path = entry.unwrap().path();
            if !path
                .extension()
                .is_some_and(|e| e == "xlsx" || e == "xlsm" || e == "ods")
            {
                continue;
            }
            let path = path.to_str().unwrap();
            let mut listed = Vm::new();
            listed.load_workbook_file(path).unwrap();
            let mut mapped = Vm::new();
            mapped.populate_from_sheets(reader::read_workbook(path).unwrap());
            assert_eq!(listed.sheet_names(), mapped.sheet_names(), "{path}");
            for name in listed.sheet_names() {
                let dump = |vm: &Vm| {
                    let mut cells: Vec<_> = vm
                        .get_sheet_cells(&name)
                        .unwrap()
                        .iter()
                        .map(|(k, v)| format!("{k:?} {v:?}"))
                        .collect();
                    cells.sort();
                    cells
                };
                assert_eq!(dump(&listed), dump(&mapped), "{path} {name}");
            }
            checked += 1;
        }
    }
    assert!(checked > 0);
}

#[test]
fn load_workbook_file_populates_cells_and_sets_active_sheet() {
    // Build a real .xlsx in-process via the existing writer (same
    // technique as lib.rs's diff_reader_tests) rather than shelling out
    // to the CLI binary — CARGO_BIN_EXE_* isn't available inside a
    // `cargo test --lib` unit test.
    let out_path = std::env::temp_dir().join("elixcee_vm_load_workbook_test.xlsx");
    let mut source_vm = Vm::new();
    source_vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    crate::save_workbook(&source_vm, out_path.to_str().unwrap()).unwrap();

    let mut vm = Vm::new();
    let names = vm.load_workbook_file(out_path.to_str().unwrap()).unwrap();
    assert_eq!(names, vec!["sheet1".to_string()]);
    assert_eq!(vm.active_sheet, "sheet1");
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
}

#[test]
fn cross_sheet_reference_to_a_cyrillic_sheet_name_recalculates() {
    // Sheet names are keyed in Unicode lower case; formula references
    // were matched in ASCII lower case, so `Расходы!A1` was an unknown
    // sheet (a recalculation error) while `расходы!A1` worked.
    let mut vm = Vm::new();
    vm.ensure_sheet("Расходы");
    vm.set_active_sheet("Расходы").unwrap();
    vm.set_cell_value(1, 1, Variant::Integer(40)).unwrap();
    vm.ensure_sheet("Итог");
    vm.set_active_sheet("Итог").unwrap();
    vm.set_cell_formula(1, 1, "=Расходы!A1+2").unwrap();
    vm.recalculate_all().unwrap();
    assert!(
        matches!(vm.get_cell(1, 1), Variant::Float(v) if v == 42.0)
            || matches!(vm.get_cell(1, 1), Variant::Integer(42)),
        "{:?}",
        vm.get_cell(1, 1)
    );
}

#[test]
fn xls_defined_names_and_date_system_survive_a_save_as_xlsx() {
    let fixture = |name: &str| format!("{}/tests/fixtures/xls/{name}", env!("CARGO_MANIFEST_DIR"));
    let mut vm = Vm::new();
    vm.load_workbook_file(&fixture("rich.xls")).unwrap();
    assert_eq!(
        vm.xl.loaded_named_ranges.get("total").map(String::as_str),
        Some("Main!$B$1")
    );
    let out = std::env::temp_dir().join(format!("elixcee_xls_names_{}.xlsx", std::process::id()));
    crate::save_workbook(&vm, out.to_str().unwrap()).unwrap();
    let xml = String::from_utf8(
        reader::read_raw_zip_entry_if_present(out.to_str().unwrap(), "xl/workbook.xml")
            .unwrap()
            .unwrap(),
    )
    .unwrap();
    assert!(
        xml.contains(r#"<definedName name="Total">Main!$B$1</definedName>"#),
        "{xml}"
    );
    // A placeholder for a newer function is not a user's name.
    assert!(!xml.contains("_xlfn."), "{xml}");

    let mut vm = Vm::new();
    vm.load_workbook_file(&fixture("d1904.xls")).unwrap();
    assert!(vm.workbook_date1904());
    crate::save_workbook(&vm, out.to_str().unwrap()).unwrap();
    let xml = String::from_utf8(
        reader::read_raw_zip_entry_if_present(out.to_str().unwrap(), "xl/workbook.xml")
            .unwrap()
            .unwrap(),
    )
    .unwrap();
    assert!(xml.contains(r#"date1904="1""#), "{xml}");
    let _ = std::fs::remove_file(out);
}

#[test]
fn load_workbook_file_propagates_date1904_metadata_to_vm() {
    // Start from a valid workbook produced by the project writer, then
    // add the standard workbookPr flag while preserving every other ZIP
    // part. This exercises the same path used by real .xlsx files.
    use std::io::{Cursor, Read, Write};
    use zip::write::SimpleFileOptions;

    let base_path = std::env::temp_dir().join(format!(
        "elixcee_vm_date1904_base_{}.xlsx",
        std::process::id()
    ));
    let out_path =
        std::env::temp_dir().join(format!("elixcee_vm_date1904_{}.xlsx", std::process::id()));
    let roundtrip_path = std::env::temp_dir().join(format!(
        "elixcee_vm_date1904_roundtrip_{}.xlsx",
        std::process::id()
    ));
    let mut source_vm = Vm::new();
    source_vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    crate::save_workbook(&source_vm, base_path.to_str().unwrap()).unwrap();

    let input = std::fs::read(&base_path).unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(input)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        if name == "xl/workbook.xml" {
            let xml = String::from_utf8(bytes).unwrap();
            let marker = xml.find('>').unwrap();
            let mut updated = String::with_capacity(xml.len() + 32);
            updated.push_str(&xml[..=marker]);
            updated.push_str("<workbookPr date1904=\"1\"/>");
            updated.push_str(&xml[marker + 1..]);
            bytes = updated.into_bytes();
        }
        writer
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        writer.write_all(&bytes).unwrap();
    }
    let rewritten = writer.finish().unwrap().into_inner();
    std::fs::write(&out_path, rewritten).unwrap();

    let mut vm = Vm::new();
    vm.load_workbook_file(out_path.to_str().unwrap()).unwrap();
    assert!(vm.workbook_date1904());
    assert!(vm.fork().workbook_date1904());
    crate::save_workbook(&vm, roundtrip_path.to_str().unwrap()).unwrap();
    assert!(reader::xlsx_date1904_for_path(roundtrip_path.to_str().unwrap()).unwrap());

    std::fs::remove_file(&base_path).unwrap();
    std::fs::remove_file(&out_path).unwrap();
    std::fs::remove_file(&roundtrip_path).unwrap();
}

#[test]
fn populate_from_sheets_lowercases_a_mixed_case_sheet_name() {
    // Regression test for the bug found while extracting
    // `load_workbook_file` out of main.rs: real Excel files commonly
    // default to a sheet named "Sheet1" (capital S), and `save_workbook`
    // always lowercases names on write — so a fixture built via
    // `save_workbook` (as in the test above) can never exercise a
    // mixed-case name and would pass identically with or without the
    // lowercasing fix. Constructing a `WorkbookSheet` directly, as a
    // real XLSX reader would produce, closes that hole.
    let mut cells = std::collections::HashMap::new();
    cells.insert((1, 1), SheetCell::Integer(42));
    let sheets = vec![WorkbookSheet {
        name: "Input".to_string(),
        cells,
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];

    let mut vm = Vm::new();
    let names = vm.populate_from_sheets(sheets);

    assert_eq!(names, vec!["input".to_string()]);
    assert_eq!(vm.active_sheet, "input");
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
    // Regression: `Vm::new()`'s default "sheet1" (pre-seeded so a
    // macro can write cells before any workbook is loaded) must not
    // survive into a loaded workbook whose real sheets are never named
    // "Sheet1" -- else the writer would carry it through as a genuine
    // extra empty sheet on save.
    assert!(!vm.xl.sheets.contains_key("sheet1"));
}

#[test]
fn populate_from_sheets_does_not_leak_the_default_sheet1_when_absent() {
    // Found via a real synthetic .xlsx round-trip: a two-sheet workbook
    // named "First"/"Second" (neither "Sheet1") gained an unrequested
    // third, empty "sheet1" on save. Root cause: `populate_from_sheets`
    // used to only ever *add* sheets via `ensure_sheet`, never clearing
    // `Vm::new()`'s pre-seeded default "sheet1" first.
    let sheets = vec![
        WorkbookSheet {
            name: "First".to_string(),
            cells: HashMap::new(),
            sheet_id: Some("5".to_string()),
            workbook_rel_id: None,
            source_part_name: None,
            merged_ranges: Vec::new(),
            hidden_rows: Vec::new(),
            hidden_columns: Vec::new(),
            raw_style_indices: HashMap::new(),
            formulas: HashMap::new(),
            cell_number_formats: HashMap::new(),
            sheet_state: None,
            row_heights: HashMap::new(),
            column_widths: Vec::new(),
            row_styles: HashMap::new(),
            column_styles: Vec::new(),
            tables: Vec::new(),
            data_validations: Vec::new(),
            conditional_format_ranges: Vec::new(),
            comment_cells: Vec::new(),
            comment_notes: Vec::new(),
            autofilter: None,
        },
        WorkbookSheet {
            name: "Second".to_string(),
            cells: HashMap::new(),
            sheet_id: Some("9".to_string()),
            workbook_rel_id: None,
            source_part_name: None,
            merged_ranges: Vec::new(),
            hidden_rows: Vec::new(),
            hidden_columns: Vec::new(),
            raw_style_indices: HashMap::new(),
            formulas: HashMap::new(),
            cell_number_formats: HashMap::new(),
            sheet_state: None,
            row_heights: HashMap::new(),
            column_widths: Vec::new(),
            row_styles: HashMap::new(),
            column_styles: Vec::new(),
            tables: Vec::new(),
            data_validations: Vec::new(),
            conditional_format_ranges: Vec::new(),
            comment_cells: Vec::new(),
            comment_notes: Vec::new(),
            autofilter: None,
        },
    ];

    let mut vm = Vm::new();
    assert!(
        vm.xl.sheets.contains_key("sheet1"),
        "sanity: default present before load"
    );
    let names = vm.populate_from_sheets(sheets);

    assert_eq!(names, vec!["first".to_string(), "second".to_string()]);
    assert_eq!(
        vm.sheet_names(),
        vec!["first".to_string(), "second".to_string()]
    );
    assert!(!vm.xl.sheets.contains_key("sheet1"));
}

#[test]
fn populate_from_sheets_keeps_a_real_sheet1_when_present() {
    // A workbook whose first real sheet actually is "Sheet1" must keep
    // behaving exactly as before -- `ensure_sheet` re-inserting the same
    // key is a no-op, not a duplicate.
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: Some("1".to_string()),
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];

    let mut vm = Vm::new();
    let names = vm.populate_from_sheets(sheets);

    assert_eq!(names, vec!["sheet1".to_string()]);
    assert_eq!(vm.sheet_names(), vec!["sheet1".to_string()]);
}

#[test]
fn load_workbook_file_reports_a_clear_error_for_a_missing_file() {
    let mut vm = Vm::new();
    let err = vm
        .load_workbook_file("/nonexistent/path/does_not_exist.xlsx")
        .unwrap_err();
    assert!(err.starts_with("cannot read"), "{:?}", err);
}

#[test]
fn load_workbook_file_preserves_the_safe_unsupported_extension_error() {
    let mut vm = Vm::new();
    let err = vm
        .load_workbook_file("/sensitive/input/location/workbook.pages")
        .unwrap_err();
    assert_eq!(err, crate::reader::unsupported_input_extension());
    assert!(!err.contains("sensitive/input/location"));
}

#[test]
fn defined_names_is_empty_when_no_workbook_is_loaded() {
    let vm = Vm::new();
    assert_eq!(vm.defined_names().unwrap(), HashMap::new());
}

#[test]
fn defined_names_errors_if_the_loaded_source_file_is_no_longer_readable() {
    let mut vm = Vm::new();
    // Simulates the source file having been deleted/moved after loading
    // -- defined_names() re-reads the ZIP on every call rather than
    // caching, so this must surface as a clear error, not a silent [].
    vm.xl.loaded_workbook_path = Some("/nonexistent/path/does_not_exist.xlsx".to_string());
    let err = vm.defined_names().unwrap_err();
    assert!(err.starts_with("cannot read"), "{:?}", err);
}

#[test]
fn deadline_none_means_unlimited_loop_execution() {
    // A loop well past the 256-iteration check gate must still run to
    // completion with no deadline set — the default, zero-overhead path.
    let mut vm = Vm::new();
    assert!(vm.deadline.is_none());
    let prog = parser::parse(
        "Sub MySub()\n    n = 0\n    For i = 1 To 2000\n        n = n + 1\n    Next i\nEnd Sub\n",
    )
    .unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.variables["n"], Variant::Integer(2000));
}

#[test]
fn instruction_budget_stops_execution_deterministically() {
    let mut vm = Vm::new();
    vm.max_instructions = Some(1);
    let prog = parser::parse("Sub MySub()\n    first = 1\n    second = 2\nEnd Sub\n").unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("BUDGET:"), "{err:?}");
    assert_eq!(vm.variables["first"], Variant::Integer(1));
    assert!(!vm.variables.contains_key("second"));
}

#[test]
fn call_depth_budget_stops_recursive_subs() {
    let mut vm = Vm::new();
    vm.max_call_depth = Some(2);
    let prog = parser::parse("Sub Main()\n    Call Main()\nEnd Sub\n").unwrap();
    let err = vm.run_sub(&prog, "main").unwrap_err();
    assert!(err.starts_with("BUDGET: VBA call depth"), "{err:?}");
}

#[test]
fn value_budgets_stop_oversized_strings_and_arrays() {
    let mut vm = Vm::new();
    vm.max_string_bytes = Some(4);
    let prog = parser::parse("Sub MySub()\n    value = \"hello\"\nEnd Sub\n").unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("BUDGET: VBA string size"), "{err:?}");
    assert!(!vm.variables.contains_key("value"));

    let mut vm = Vm::new();
    vm.max_array_elements = Some(1);
    let prog = parser::parse("Sub MySub()\n    value = Array(1, 2)\nEnd Sub\n").unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("BUDGET: VBA array element"), "{err:?}");
}

#[test]
fn native_values_are_budget_checked_once_before_execution() {
    let mut vm = Vm::new();
    vm.max_string_bytes = Some(4);
    vm.variables
        .insert("native".into(), Variant::Str("hello".into()));
    let prog = parser::parse("Sub MySub()\n    reached = 1\nEnd Sub\n").unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("BUDGET: VBA string size"), "{err:?}");
    assert!(!vm.variables.contains_key("reached"));
}

#[test]
fn array_element_assignment_is_checked_at_the_mutation_boundary() {
    let mut vm = Vm::new();
    vm.max_string_bytes = Some(4);
    let prog = parser::parse("Sub MySub()\n    Dim items(0)\n    items(0) = \"hello\"\nEnd Sub\n")
        .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("BUDGET: VBA string size"), "{err:?}");
    assert_eq!(
        vm.variables["items"],
        Variant::VbaArray(Box::new(VbaArray {
            bounds: vec![ArrayBound { lower: 0, upper: 0 }],
            elements: vec![Variant::Empty],
        }))
    );
}

#[test]
fn cell_budget_stops_workbook_growth() {
    let mut vm = Vm::new();
    vm.max_cells = Some(1);
    let prog = parser::parse(
        "Sub MySub()\n    Cells(1, 1).Value = 1\n    Cells(1, 2).Value = 2\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("BUDGET: VBA cell count"), "{err:?}");
}

#[test]
fn blocked_external_effects_fail_even_with_resume_next() {
    let mut vm = Vm::new();
    let prog = parser::parse(
            "Sub MySub()\n    On Error Resume Next\n    Set d = CreateObject(\"Scripting.FileSystemObject\")\n    done = 1\nEnd Sub\n",
        )
        .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(
        err.starts_with("SECURITY: blocked external VBA effect"),
        "{err:?}"
    );
    assert_eq!(
        vm.take_runtime_failure(),
        Some(RuntimeFailureKind::SecurityBlockedExternalEffect)
    );
    assert!(!vm.variables.contains_key("done"));
}

#[test]
fn workbook_save_and_close_are_blocked_as_external_effects() {
    let mut vm = Vm::new();
    let prog =
        parser::parse("Sub MySub()\n    ThisWorkbook.Save\n    ThisWorkbook.Close\nEnd Sub\n")
            .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(
        err.starts_with("SECURITY: blocked external VBA effect"),
        "{err:?}"
    );
    assert_eq!(
        vm.take_runtime_failure(),
        Some(RuntimeFailureKind::SecurityBlockedExternalEffect)
    );
}

#[test]
fn deadline_exceeded_stops_a_tight_for_loop_with_a_timeout_error() {
    let mut vm = Vm::new();
    vm.deadline = Some(std::time::Instant::now()); // already past
    let prog = parser::parse(
        "Sub MySub()\n    For i = 1 To 100000000\n        n = i\n    Next i\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("TIMEOUT:"), "{:?}", err);
}

#[test]
fn deadline_exceeded_stops_a_tight_do_loop_with_a_timeout_error() {
    let mut vm = Vm::new();
    vm.deadline = Some(std::time::Instant::now());
    let prog = parser::parse(
            "Sub MySub()\n    i = 0\n    Do While i < 100000000\n        i = i + 1\n    Loop\nEnd Sub\n",
        )
        .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("TIMEOUT:"), "{:?}", err);
}

#[test]
fn cancellation_flag_stops_a_tight_for_loop() {
    let mut vm = Vm::new();
    let cancellation = Arc::new(std::sync::atomic::AtomicBool::new(true));
    vm.set_cancellation(Some(cancellation));
    let prog = parser::parse(
        "Sub MySub()\n    For i = 1 To 100000000\n        n = i\n    Next i\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.starts_with("CANCELED:"), "{:?}", err);
}

// ── Milestone B6b: Copy/Paste shape diagnosis + Clipboard state ─────────

#[test]
fn bare_copy_then_paste_special_round_trips_matching_shapes() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(1,2).Value = 20\n    \
             Cells(2,1).Value = 30\n    Cells(2,2).Value = 40\n    \
             Range(\"A1:B2\").Copy\n    Range(\"E1:F2\").PasteSpecial\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(10));
    assert_eq!(vm.get_cell(1, 6), Variant::Integer(20));
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(30));
    assert_eq!(vm.get_cell(2, 6), Variant::Integer(40));
}

#[test]
fn transpose_true_swaps_rows_and_columns_on_paste() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(1,2).Value = 20\n    \
             Range(\"A1:B1\").Copy\n    Range(\"E1:E2\").PasteSpecial Transpose:=True\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(20));
}

#[test]
fn copy_and_paste_special_keep_formula_values_and_formats_distinct() {
    let vm = run(r#"
Sub MySub()
    Range("A1").Value = 4
    Range("A2").Value = 9
    Range("B1").Formula = "=A1*2"
    Range("B1").NumberFormat = "0.000"
    Range("B1").Copy Destination:=Range("B2")
    Range("B1").Copy
    Range("A1").Value = 7
    Range("C1").PasteSpecial Paste:=xlPasteValues
    Range("D1").Value = 17
    Range("B1").Copy
    Range("D1").PasteSpecial xlPasteFormats
    Range("A1:A2").Copy
    Range("D1:E1").PasteSpecial Paste:=xlPasteValues, Operation:=xlPasteSpecialOperationAdd, Transpose:=True
    Range("F1").Formula = "=ROW()+COLUMN()"
    Range("G1").Formula = "=F1*2"
    Range("F1:G1").Copy
    Range("H2").PasteSpecial Paste:=xlPasteFormulas, Transpose:=True
    Range("J2").Value = 17
    Range("A2:A3").Copy
    Range("J1:J2").PasteSpecial Paste:=xlPasteValues, SkipBlanks:=True
End Sub
"#);

    assert_eq!(
        vm.cells().get(&(2, 2)).unwrap().formula.as_deref(),
        Some("=A2*2")
    );
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(18));
    assert_eq!(vm.get_cell_number_format(2, 2), Some("0.000"));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(14));
    assert!(vm.cells().get(&(1, 3)).unwrap().formula.is_none());
    assert_eq!(vm.get_cell(1, 4), Variant::Float(24.0));
    assert_eq!(vm.get_cell_number_format(1, 4), Some("0.000"));
    assert_eq!(
        vm.cells().get(&(3, 8)).unwrap().formula.as_deref(),
        Some("=H2*2")
    );
    assert_eq!(vm.get_cell(3, 8), Variant::Integer(20));
    assert_eq!(vm.get_cell(2, 10), Variant::Integer(17));
}

#[test]
fn paste_dispatches_worksheet_change_for_the_expanded_destination() {
    let program = parser::parse(
        r#"
Sub MySub()
    Range("A1").Value = 7
    Range("A2").Value = 11
    Range("A1:A2").Copy Destination:=Range("B2")
    Range("A1:A2").Copy
    Range("C2").PasteSpecial Paste:=xlPasteValues
    Range("D2").PasteSpecial Paste:=xlPasteFormats
    Range("D3").PasteSpecial Paste:=xlPasteColumnWidths
    Application.EnableEvents = False
    Range("B5").PasteSpecial Paste:=xlPasteValues
    Application.EnableEvents = True
End Sub

Sub Worksheet_Change(ByVal Target As Range)
    If Target.Column >= 2 And Target.Column <= 4 Then
        Range("F1").Value = Range("F1").Value + 1
        Range("F2").Value = Range("F2").Value & "|" & Target.Address
    End If
End Sub
"#,
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_with_events(&program, "MySub").unwrap();
    assert_eq!(vm.get_cell(1, 6), Variant::Integer(4));
    assert_eq!(
        vm.get_cell(2, 6),
        Variant::Str("|$B$2:$B$3|$C$2:$C$3|$D$2:$D$3|$D$3:$D$4".into())
    );
    assert_eq!(vm.get_cell(5, 2), Variant::Integer(7));
}

#[test]
fn transpose_paste_leaves_mixed_and_absolute_references_fixed() {
    let vm = run(r#"
Sub MySub()
    Range("C4").Formula = "=A3+$A3+A$3+$A$3"
    Range("C4").Copy
    Dim target As Range
    Set target = Range("F8")
    target.PasteSpecial Paste:=xlPasteFormulas, Transpose:=True
End Sub
"#);
    assert_eq!(
        vm.cells().get(&(8, 6)).unwrap().formula.as_deref(),
        Some("=E6+$A3+A$3+$A$3")
    );
}

#[test]
fn paste_shape_mismatch_is_a_hard_error_with_evidence() {
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:C10\").Copy\n    Range(\"E1:F10\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("shape mismatch"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::PasteShapeMismatch {
            source_addr,
            source_rows,
            source_cols,
            dest_addr,
            dest_rows,
            dest_cols,
            dest_row1,
            dest_col1,
            transpose,
            copy_span,
        }) => {
            assert_eq!(source_addr, "A1:C10");
            assert_eq!((source_rows, source_cols), (10, 3));
            assert_eq!(dest_addr, "E1:F10");
            assert_eq!((dest_rows, dest_cols), (10, 2));
            assert_eq!((dest_row1, dest_col1), (1, 5));
            assert!(!transpose);
            assert!(copy_span.is_some());
        }
        other => panic!("expected PasteShapeMismatch, got {:?}", other),
    }
}

#[test]
fn paste_without_a_prior_copy_is_a_hard_error() {
    let prog = parser::parse("Sub MySub()\n    Range(\"A1\").PasteSpecial\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("Clipboard is empty"), "{:?}", err);
    assert_eq!(
        vm.take_resolution_failure(),
        Some(ResolutionFailureKind::PasteWithoutCopy {
            dest_addr: "A1".to_string()
        })
    );
}

// ── Milestone B7a: multi-area Range foundation ───────────────────────────

#[test]
fn rect_and_range_ref_helpers_report_dimensions_and_area_count() {
    let a = Rect {
        start_row: 1,
        start_col: 1,
        end_row: 10,
        end_col: 3,
    };
    assert_eq!((a.rows(), a.cols()), (10, 3));

    let single = RangeRef::single("sheet1".to_string(), a);
    assert!(single.is_single_area());
    assert_eq!(single.single_rect(), Some(&a));
    assert_eq!(single.cell_count(), 30);

    let b = Rect {
        start_row: 1,
        start_col: 5,
        end_row: 4,
        end_col: 5,
    };
    let multi = RangeRef {
        sheet: "sheet1".to_string(),
        areas: vec![a, b],
    };
    assert!(!multi.is_single_area());
    assert_eq!(multi.single_rect(), None);
    assert_eq!(multi.cell_count(), 30 + 4);
}

#[test]
fn parse_multi_area_addr_returns_one_rect_for_a_plain_range() {
    assert_eq!(
        parse_multi_area_addr("A1:C10"),
        Some(vec![Rect {
            start_row: 1,
            start_col: 1,
            end_row: 10,
            end_col: 3
        }])
    );
}

#[test]
fn parse_multi_area_addr_splits_multiple_comma_separated_pieces() {
    assert_eq!(
        parse_multi_area_addr("A1:A10,C1:C10"),
        Some(vec![
            Rect {
                start_row: 1,
                start_col: 1,
                end_row: 10,
                end_col: 1
            },
            Rect {
                start_row: 1,
                start_col: 3,
                end_row: 10,
                end_col: 3
            },
        ])
    );
}

#[test]
fn parse_multi_area_addr_rejects_a_malformed_piece() {
    assert_eq!(parse_multi_area_addr("A1:A10,bogus"), None);
}

#[test]
fn range_copy_of_a_multi_area_source_populates_clipboard_areas_without_snapshotting_cells() {
    let prog = parser::parse("Sub MySub()\n    Range(\"A1:A10,C1:C10\").Copy\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    let clip = vm
        .xl
        .clipboard
        .as_ref()
        .expect("Copy should have populated the clipboard");
    assert_eq!(
        clip.areas,
        vec![
            Rect {
                start_row: 1,
                start_col: 1,
                end_row: 10,
                end_col: 1
            },
            Rect {
                start_row: 1,
                start_col: 3,
                end_row: 10,
                end_col: 3
            },
        ]
    );
    assert!(
        clip.cells.is_empty(),
        "multi-area Copy shouldn't snapshot per-area cell values in v1: {:?}",
        clip.cells
    );
}

#[test]
fn multi_area_source_pasted_into_single_area_destination_reports_the_completion_condition() {
    let prog = parser::parse(
            "Sub MySub()\n    Range(\"A1:A10,C1:C10\").Copy\n    Range(\"E1:F10\").PasteSpecial\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("disjoint areas"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::MultiAreaToSingleAreaPaste {
            source_areas,
            destination_areas,
        }) => {
            assert_eq!(
                source_areas,
                vec![
                    Rect {
                        start_row: 1,
                        start_col: 1,
                        end_row: 10,
                        end_col: 1
                    },
                    Rect {
                        start_row: 1,
                        start_col: 3,
                        end_row: 10,
                        end_col: 3
                    },
                ]
            );
            assert_eq!(
                destination_areas,
                vec![Rect {
                    start_row: 1,
                    start_col: 5,
                    end_row: 10,
                    end_col: 6
                }]
            );
        }
        other => panic!("expected MultiAreaToSingleAreaPaste, got {:?}", other),
    }
}

#[test]
fn multi_area_source_and_destination_with_differing_area_counts_reports_count_mismatch() {
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:A10,C1:C10,E1:E10\").Copy\n    \
             Range(\"G1:G10,I1:I10\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("3 areas"), "{:?}", err);
    assert!(err.contains("2 areas"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::MultiAreaCountMismatch {
            source_areas,
            destination_areas,
        }) => {
            assert_eq!(source_areas.len(), 3);
            assert_eq!(destination_areas.len(), 2);
        }
        other => panic!("expected MultiAreaCountMismatch, got {:?}", other),
    }
}

#[test]
fn multi_area_source_and_destination_with_matching_counts_but_differing_shapes_reports_shape_mismatch()
 {
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:A10,C1:C10\").Copy\n    \
             Range(\"G1:G10,I1:J10\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("area 2"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::MultiAreaShapeMismatch {
            area_index,
            source_area,
            destination_area,
        }) => {
            assert_eq!(area_index, 2);
            assert_eq!(
                source_area,
                Rect {
                    start_row: 1,
                    start_col: 3,
                    end_row: 10,
                    end_col: 3
                }
            );
            assert_eq!(
                destination_area,
                Rect {
                    start_row: 1,
                    start_col: 9,
                    end_row: 10,
                    end_col: 10
                }
            );
        }
        other => panic!("expected MultiAreaShapeMismatch, got {:?}", other),
    }
}

#[test]
fn single_area_source_pasted_into_multi_area_destination_reports_paste_unsupported() {
    let prog = parser::parse(
            "Sub MySub()\n    Range(\"A1:B10\").Copy\n    Range(\"E1:E10,G1:G10\").PasteSpecial\nEnd Sub\n",
        )
        .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("not yet supported"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::MultiAreaPasteUnsupported {
            source_areas,
            destination_areas,
        }) => {
            assert_eq!(source_areas.len(), 1);
            assert_eq!(destination_areas.len(), 2);
        }
        other => panic!("expected MultiAreaPasteUnsupported, got {:?}", other),
    }
}

// ── Milestone B7c item 1: Range object variables ────────────────────────

#[test]
fn set_and_dot_value_read_write_a_range_object_through_to_the_sheet() {
    let vm = run("Sub MySub()\n    Set rng = Range(\"B2\")\n    rng.Value = 42\nEnd Sub\n");
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(42));
}

#[test]
fn set_reference_semantics_a_third_party_write_is_visible_through_every_alias() {
    // The discriminating case: `Set b = a` must NOT snapshot A1's
    // value at `Set`-time — it must alias the same coordinates, so a
    // write through a completely different path (a plain
    // `Range("A1").Value =`, not through `a` or `b`) is still visible
    // when reading `b.Value` afterwards. A value-copy implementation
    // would fail this (it would see whatever A1 held at `Set` time,
    // i.e. Empty).
    let vm = run(
        "Sub MySub()\n    Set a = Range(\"A1\")\n    Set b = a\n    \
             Range(\"A1\").Value = 9\n    x = b.Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(9));
}

#[test]
fn range_object_value_read_for_a_multi_cell_area_returns_an_array() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,2).Value = 2\n    \
             Set rng = Range(\"A1:B1\")\n    x = rng.Value\nEnd Sub\n",
    );
    assert_eq!(
        vm.variables["x"],
        range_value_array(1, 2, vec![Variant::Integer(1), Variant::Integer(2)])
    );
}

#[test]
fn set_with_an_unresolved_bare_identifier_is_a_no_op_not_a_hard_error() {
    // `Set rng = Nothing` (and any other unmodeled bare object
    // keyword, e.g. a future `ActiveSheet` before item 6 lands) must
    // degrade gracefully — see the doc comment on `Stmt::Set`'s VM
    // handler.
    let vm = run("Sub MySub()\n    Set rng = Nothing\n    x = 1\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(1));
}

#[test]
fn range_object_copy_and_paste_round_trips_through_an_object_variable_source() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 7\n    Set rng = Range(\"A1\")\n    \
             rng.Copy\n    Range(\"C3\").PasteSpecial\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(7));
}

// ── Milestone B7c item 2: Union ──────────────────────────────────────────

#[test]
fn union_combines_two_ranges_into_one_multi_area_object() {
    let vm = run(
        "Sub MySub()\n    Set u = Union(Range(\"A1:A2\"), Range(\"C1:C2\"))\n    \
             n = u.Areas.Count\nEnd Sub\n",
    );
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

#[test]
fn union_accepts_object_variables_not_only_range_literals() {
    let vm = run(
        "Sub MySub()\n    Set a = Range(\"A1:A2\")\n    Set b = Range(\"C1:C2\")\n    \
             Set u = Union(a, b)\n    n = u.Areas.Count\nEnd Sub\n",
    );
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

// ── Milestone B7c item 3: .Areas ─────────────────────────────────────────

#[test]
fn areas_count_is_1_for_a_single_area_range() {
    let vm = run("Sub MySub()\n    Set rng = Range(\"A1:B2\")\n    n = rng.Areas.Count\nEnd Sub\n");
    assert_eq!(vm.variables["n"], Variant::Integer(1));
}

#[test]
fn areas_index_returns_the_nth_single_area_range_1_based() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 11\n    Cells(1,3).Value = 33\n    \
             Set u = Range(\"A1,C1\")\n    Set second = u.Areas(2)\n    x = second.Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(33));
}

#[test]
fn areas_index_out_of_range_is_a_runtime_error() {
    let prog = parser::parse(
        "Sub MySub()\n    Set u = Range(\"A1,C1\")\n    Set bad = u.Areas(3)\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("out of range"), "{:?}", err);
}

// ── Range.SpecialCells ──────────────────────────────────────────────────

#[test]
fn specialcells_visible_excludes_a_hidden_row() {
    let mut vm = Vm::new();
    vm.xl.sheet_visibility.insert(
        "sheet1".to_string(),
        SheetVisibility {
            hidden_rows: vec![Interval { start: 2, end: 2 }],
            hidden_columns: vec![],
        },
    );
    let prog = parser::parse(
            "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    Cells(3,1).Value = 3\n    \
             Set rng = Range(\"A1:A3\")\n    Set vis = rng.SpecialCells(xlCellTypeVisible)\n    \
             n = vis.Areas.Count\nEnd Sub\n",
        )
        .unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    // Row 2 is hidden, splitting A1:A3 into two visible areas: A1 and A3.
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

#[test]
fn specialcells_visible_is_the_whole_range_when_nothing_is_hidden() {
    let vm = run(
        "Sub MySub()\n    Set rng = Range(\"A1:A3\")\n    Set vis = rng.SpecialCells(xlCellTypeVisible)\n    \
             n = vis.Areas.Count\nEnd Sub\n",
    );
    assert_eq!(vm.variables["n"], Variant::Integer(1));
}

#[test]
fn specialcells_constants_and_formulas_honor_the_value_type_mask() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = \"text\"\n    \
             Cells(3,1).Value = True\n    Range(\"A4\").Formula = \"=1+1\"\n    \
             Set constants = Range(\"A1:A4\").SpecialCells(xlCellTypeConstants, xlNumbers + xlLogical)\n    \
             Set formulas = Range(\"A1:A4\").SpecialCells(xlCellTypeFormulas, xlNumbers)\n    \
             constantAreas = constants.Areas.Count\n    formulaValue = formulas.Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["constantareas"], Variant::Integer(2));
    assert_eq!(vm.variables["formulavalue"], Variant::Integer(2));
}

#[test]
fn specialcells_blanks_coalesces_adjacent_blank_cells() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(4,1).Value = 4\n    \
             Set blanks = Range(\"A1:A4\").SpecialCells(xlCellTypeBlanks)\n    \
             n = blanks.Areas.Count\nEnd Sub\n",
    );
    assert_eq!(vm.variables["n"], Variant::Integer(1));
    let ObjectRef::Range(blanks) = &vm.vba.object_variables["blanks"] else {
        panic!("expected range");
    };
    assert_eq!(blanks.areas[0].start_row, 2);
    assert_eq!(blanks.areas[0].end_row, 3);
}

#[test]
fn specialcells_last_cell_returns_the_used_range_bottom_right_cell() {
    let vm = run(
        "Sub MySub()\n    Cells(2,2).Value = 1\n    Cells(7,5).Value = 9\n    \
             Set last = Range(\"A1:J10\").SpecialCells(xlCellTypeLastCell)\n    \
             x = last.Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(9));
}

#[test]
fn specialcells_validation_format_conditions_and_comments_use_loaded_metadata() {
    let mut vm = Vm::new();
    let mut same = sample_dv_rule(vec![((1, 1), (1, 1)), ((3, 1), (3, 1))]);
    same.raw_span.clear();
    let mut different = sample_dv_rule(vec![((2, 1), (2, 1))]);
    different.validation_type = "whole".to_string();
    vm.xl
        .data_validations
        .insert("sheet1".to_string(), vec![same, different]);
    vm.xl.conditional_format_ranges.insert(
        "sheet1".to_string(),
        vec![
            vec![((1, 1), (1, 1)), ((3, 1), (3, 1))],
            vec![((2, 1), (2, 1))],
        ],
    );
    vm.xl
        .comment_cells
        .insert("sheet1".to_string(), HashSet::from([(2, 1), (3, 1)]));
    let prog = parser::parse(
            "Sub MySub()\n    Set allDv = Range(\"A1:A3\").SpecialCells(xlCellTypeAllValidation)\n    \
             Set sameDv = Range(\"A1:A3\").SpecialCells(xlCellTypeSameValidation)\n    \
             Set allCf = Range(\"A1:A3\").SpecialCells(xlCellTypeAllFormatConditions)\n    \
             Set sameCf = Range(\"A1:A3\").SpecialCells(xlCellTypeSameFormatConditions)\n    \
             Set notes = Range(\"A1:A3\").SpecialCells(xlCellTypeComments)\n    \
             allDvN = allDv.Areas.Count\n    sameDvN = sameDv.Areas.Count\n    \
             allCfN = allCf.Areas.Count\n    sameCfN = sameCf.Areas.Count\n    noteN = notes.Areas.Count\nEnd Sub\n",
        )
        .unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.variables["alldvn"], Variant::Integer(1));
    assert_eq!(vm.variables["samedvn"], Variant::Integer(2));
    assert_eq!(vm.variables["allcfn"], Variant::Integer(1));
    assert_eq!(vm.variables["samecfn"], Variant::Integer(2));
    assert_eq!(vm.variables["noten"], Variant::Integer(1));
}

#[test]
fn specialcells_reports_no_matches_and_enforces_scan_budget() {
    let prog = parser::parse(
        "Sub MySub()\n    Set none = Range(\"A1:A2\").SpecialCells(xlCellTypeConstants)\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("no cells were found (Error 1004)"), "{err}");

    let prog = parser::parse(
        "Sub MySub()\n    Set blanks = Range(\"A1:A3\").SpecialCells(xlCellTypeBlanks)\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.max_cells = Some(2);
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("SpecialCells scan limit exceeded"), "{err}");
}

// ── Milestone B7c item 5: multi-area Copy/Paste ──────────────────────────

#[test]
fn matching_shape_multi_area_paste_actually_completes() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,3).Value = 3\n    \
             Range(\"A1:A1,C1:C1\").Copy\n    Range(\"E1:E1,G1:G1\").PasteSpecial\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 7), Variant::Integer(3));
}

#[test]
fn matching_shape_multi_area_paste_from_a_union_object_variable() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 10\n    Cells(2,1).Value = 20\n    \
             Cells(1,3).Value = 30\n    Cells(2,3).Value = 40\n    \
             Set u = Union(Range(\"A1:A2\"), Range(\"C1:C2\"))\n    u.Copy\n    \
             Range(\"E1:E2,G1:G2\").PasteSpecial\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(20));
    assert_eq!(vm.get_cell(1, 7), Variant::Integer(30));
    assert_eq!(vm.get_cell(2, 7), Variant::Integer(40));
}

#[test]
fn matching_shape_multi_area_paste_with_transpose_still_errors_instead_of_silently_mis_pasting() {
    // `transpose` isn't modeled for the multi-area execution path — it
    // must fall through to the pre-existing diagnose-only error rather
    // than silently writing UN-transposed data while claiming success.
    let prog = parser::parse(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(1,3).Value = 3\n    \
             Range(\"A1:A1,C1:C1\").Copy\n    \
             Range(\"E1:E1,G1:G1\").PasteSpecial Transpose:=True\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("not yet supported"), "{:?}", err);
    assert_eq!(vm.get_cell(1, 5), Variant::Empty);
    assert_eq!(vm.get_cell(1, 7), Variant::Empty);
}

#[test]
fn cutcopymode_false_clears_the_clipboard_so_a_later_paste_fails() {
    let prog = parser::parse(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Range(\"A1\").Copy\n    \
             Application.CutCopyMode = False\n    Range(\"B1\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("Clipboard is empty"), "{:?}", err);
}

#[test]
fn copy_destination_to_a_matching_shape_range_writes_there_correctly() {
    // Closes a latent bug: the old `RangeCopy` execution parsed `dst`
    // via `parse_cell_addr` (single-cell only) and silently fell back
    // to the source's own top-left cell for any real range address —
    // never noticed because no prior test exercised a range Destination.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 1\n    Cells(2,1).Value = 2\n    \
             Cells(3,1).Value = 3\n    Range(\"A1:A3\").Copy Destination:=Range(\"B1:B3\")\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(3));
}

#[test]
fn copy_destination_shape_mismatch_is_also_a_hard_error() {
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:C10\").Copy Destination:=Range(\"E1:F10\")\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("shape mismatch"), "{:?}", err);
}

#[test]
fn single_cell_source_fills_a_larger_destination_range_without_a_shape_error() {
    // Real Excel's well-known "paste one value into many cells" fill
    // behavior — not a shape mismatch, even though 1x1 != 10x1.
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 42\n    Range(\"A1\").Copy\n    \
             Range(\"B1:B10\").PasteSpecial\nEnd Sub\n",
    );
    for row in 1..=10 {
        assert_eq!(vm.get_cell(row, 2), Variant::Integer(42), "row {}", row);
    }
}

#[test]
fn worksheet_paste_destination_writes_into_the_named_sheet() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 7\n    Range(\"A1\").Copy\n    \
             Worksheets(\"Sheet1\").Paste Destination:=Range(\"C1\")\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(7));
}

// ── Milestone B6c: sheet protection diagnosis ───────────────────────────

#[test]
fn protecting_a_sheet_blocks_a_later_cell_write() {
    let prog = parser::parse(
        "Sub MySub()\n    Worksheets(\"Sheet1\").Protect\n    Cells(1,1).Value = 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("protected"), "{:?}", err);
    assert_eq!(
        vm.take_resolution_failure(),
        Some(ResolutionFailureKind::SheetProtected {
            sheet: "sheet1".to_string()
        })
    );
}

#[test]
fn unprotecting_a_sheet_restores_write_access() {
    let vm = run("Sub MySub()\n    Worksheets(\"Sheet1\").Protect\n    \
             Worksheets(\"Sheet1\").Unprotect\n    Cells(1,1).Value = 42\nEnd Sub\n");
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
}

#[test]
fn protection_does_not_block_reads() {
    let vm = run(
        "Sub MySub()\n    Cells(1,1).Value = 5\n    Worksheets(\"Sheet1\").Protect\n    \
             x = Cells(1,1).Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(5));
}

#[test]
fn protecting_a_nonexistent_sheet_is_a_hard_error_unconditionally() {
    // Unconditional (not gated behind strict_resolution) — brand-new
    // construct, same precedent as `WorkbookQualifiedSheet`.
    let prog =
        parser::parse("Sub MySub()\n    Worksheets(\"NoSuchSheet\").Protect\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    assert!(!vm.strict_resolution);
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("not found"), "{:?}", err);
    assert!(matches!(
        vm.take_resolution_failure(),
        Some(ResolutionFailureKind::WorksheetNotFound(_))
    ));
}

#[test]
fn protect_accepts_and_discards_a_password_kwarg() {
    let prog = parser::parse(
        "Sub MySub()\n    Worksheets(\"Sheet1\").Protect Password:=\"secret\"\n    \
             Cells(1,1).Value = 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("protected"), "{:?}", err);
}

#[test]
fn protect_user_interface_only_true_does_not_block_macro_writes() {
    // Real Excel's UserInterfaceOnly:=True blocks manual UI edits but
    // not macro writes — this is the standard idiom for a sheet a
    // macro must keep writing to while the user can't touch it by hand.
    let vm = run(
        "Sub MySub()\n    Worksheets(\"Sheet1\").Protect UserInterfaceOnly:=True\n    \
             Cells(1,1).Value = 42\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
}

#[test]
fn protect_user_interface_only_false_still_blocks_macro_writes() {
    let prog = parser::parse(
        "Sub MySub()\n    Worksheets(\"Sheet1\").Protect UserInterfaceOnly:=False\n    \
             Cells(1,1).Value = 1\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("protected"), "{:?}", err);
}

#[test]
fn range_write_range_clear_and_copy_paste_are_all_blocked_by_protection() {
    let cases = [
        "Range(\"A1\").Value = 1",
        "Range(\"A1\").ClearContents",
        "Range(\"A1\").Copy Destination:=Range(\"B1\")",
    ];
    for stmt in cases {
        let src = format!(
            "Sub MySub()\n    Worksheets(\"Sheet1\").Protect\n    {}\nEnd Sub\n",
            stmt
        );
        let prog = parser::parse(&src).unwrap();
        let mut vm = Vm::new();
        let err = vm.run_sub(&prog, "mysub").unwrap_err();
        assert!(err.contains("protected"), "stmt {:?}: {:?}", stmt, err);
    }
}

#[test]
fn sheets_delete_is_blocked_on_a_protected_sheet() {
    let prog = parser::parse(
        "Sub MySub()\n    Worksheets(\"Extra\").Cells(1,1).Value = 1\n    \
             Worksheets(\"Extra\").Protect\n    Sheets(\"Extra\").Delete\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("protected"), "{:?}", err);
}

// ── Milestone B6c2: merged-cell-aware Paste diagnosis ───────────────────

/// There's no VBA construct to create a merge (out of scope — see the
/// plan's non-goals), so tests inject `merged_ranges` directly, the same
/// way a real `.xlsx`/`.ods` reader would via `populate_from_sheets`.
fn vm_with_merge(sheet: &str, rect: MergeRect) -> Vm {
    let mut vm = Vm::new();
    vm.xl.merged_ranges.insert(sheet.to_string(), vec![rect]);
    vm
}

#[test]
fn paste_into_non_anchor_merged_cell_is_a_hard_error() {
    // Sheet1 has a merge B1:D1 (cols 2-4, row 1); pasting into C1 (a
    // covered cell of that merge, not its top-left B1) must fail.
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4)));
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1\").Copy\n    Range(\"C1\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("top-left"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::PasteIntoNonAnchorMergedCell {
            dest_addr,
            dest_sheet,
            merged_range,
            ..
        }) => {
            assert_eq!(dest_addr, "C1");
            assert_eq!(dest_sheet, "sheet1");
            assert_eq!(merged_range, ((1, 2), (1, 4)));
        }
        other => panic!("expected PasteIntoNonAnchorMergedCell, got {:?}", other),
    }
}

#[test]
fn paste_into_a_merges_own_anchor_cell_succeeds() {
    // Pasting into B1 itself (the merge's top-left) is the normal way
    // to write to a merged cell in real Excel — must not error.
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4)));
    let prog = parser::parse(
        "Sub MySub()\n    Cells(1,1).Value = 42\n    Range(\"A1\").Copy\n    \
             Range(\"B1\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(42));
}

#[test]
fn paste_partial_merged_range_is_a_hard_error() {
    // Merge B1:D1 spans cols 2-4; a paste destination of only B1:C1
    // (cols 2-3) crosses part of it without covering it fully.
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4)));
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:B1\").Copy\n    Range(\"B1:C1\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("partially overlaps"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::PastePartialMergedRange {
            dest_addr,
            dest_sheet,
            conflicts,
            ..
        }) => {
            assert_eq!(dest_addr, "B1:C1");
            assert_eq!(dest_sheet, "sheet1");
            assert_eq!(conflicts, vec![((1, 2), (1, 4))]);
        }
        other => panic!("expected PastePartialMergedRange, got {:?}", other),
    }
}

#[test]
fn paste_merge_layout_mismatch_reports_the_correct_root_cause() {
    // The user's own motivating example: same shape (10x3), but the
    // destination has a merged first row (E1:G1) the source doesn't.
    let mut vm = vm_with_merge("sheet1", ((1, 5), (1, 7)));
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:C10\").Copy\n    Range(\"E1:G10\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("layouts differ"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::PasteMergeLayoutMismatch {
            source_addr,
            source_sheet,
            dest_addr,
            dest_sheet,
            conflicts,
            ..
        }) => {
            assert_eq!(source_addr, "A1:C10");
            assert_eq!(source_sheet, "sheet1");
            assert_eq!(dest_addr, "E1:G10");
            assert_eq!(dest_sheet, "sheet1");
            assert_eq!(conflicts, vec![((1, 5), (1, 7))]);
        }
        other => panic!("expected PasteMergeLayoutMismatch, got {:?}", other),
    }
}

#[test]
fn matching_merge_layouts_on_both_sides_paste_cleanly() {
    // Source A1:C10 has a merged first row (A1:C1); destination E1:G10
    // has a merged first row at the same relative position (E1:G1) —
    // identical layouts must not be flagged as a mismatch.
    let mut vm = Vm::new();
    vm.xl.merged_ranges.insert(
        "sheet1".to_string(),
        vec![((1, 1), (1, 3)), ((1, 5), (1, 7))],
    );
    let prog = parser::parse(
        "Sub MySub()\n    Cells(2,1).Value = 42\n    Range(\"A1:C10\").Copy\n    \
             Range(\"E1:G10\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.get_cell(2, 5), Variant::Integer(42));
}

#[test]
fn matching_merge_layouts_paste_cleanly_with_transpose() {
    // Source A1:C2 (2 rows x 3 cols) has a merge in its top row spanning
    // its last 2 cols (B1:C1, relative (0,1)-(0,2)). Transpose:=True
    // swaps rows/cols, so the matching destination shape is 3 rows x 2
    // cols (E1:F3); the merge that lines up after transposing is a
    // 2-row x 1-col merge in the *second column-worth-of-source's-rows*
    // position — E2:E3 (rows 2-3, col E only), not E1:E2. This position
    // (not just matching dimensions) only lines up if `do_paste`
    // actually applies the `(rr,rc) -> (rc,rr)` swap to the destination
    // merge's relative coordinates before comparing — a naive
    // non-transposed comparison would flag this as a mismatch instead.
    let mut vm = Vm::new();
    vm.xl.merged_ranges.insert(
        "sheet1".to_string(),
        vec![((1, 2), (1, 3)), ((2, 5), (3, 5))],
    );
    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1:C2\").Copy\n    \
             Range(\"E1:F3\").PasteSpecial Transpose:=True\nEnd Sub\n",
    )
    .unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
}

#[test]
fn populate_from_sheets_threads_merged_ranges_into_the_vm() {
    // Every other B6c2 test injects `vm.merged_ranges` directly
    // (`vm_with_merge`), bypassing `populate_from_sheets` entirely — so
    // the actual reader -> VM wiring added to `populate_from_sheets`
    // (the `if !sheet_data.merged_ranges.is_empty() { .. }` block) was
    // never exercised by any test. Mixed-case "Input" also confirms the
    // merge map is keyed lowercase, same as `active_sheet`/`sheets`.
    let mut cells = std::collections::HashMap::new();
    cells.insert((1, 1), SheetCell::Integer(1));
    let sheets = vec![WorkbookSheet {
        name: "Input".to_string(),
        cells,
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: vec![((1, 2), (1, 4))],
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);

    let prog = parser::parse(
        "Sub MySub()\n    Range(\"A1\").Copy\n    Range(\"C1\").PasteSpecial\nEnd Sub\n",
    )
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(err.contains("top-left"), "{:?}", err);
    match vm.take_resolution_failure() {
        Some(ResolutionFailureKind::PasteIntoNonAnchorMergedCell { dest_sheet, .. }) => {
            assert_eq!(dest_sheet, "input");
        }
        other => panic!("expected PasteIntoNonAnchorMergedCell, got {:?}", other),
    }
}

// ── P1 remainder: merge_cells / unmerge_cells ────────────────────────────

#[test]
fn merge_cells_rejects_a_single_cell_range() {
    let mut vm = Vm::new();
    let err = vm.merge_cells("sheet1", 1, 1, 1, 1).unwrap_err();
    assert!(err.contains("at least 2 cells"), "{:?}", err);
}

#[test]
fn merge_cells_rejects_a_range_that_overlaps_an_existing_merge() {
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4))); // B1:D1
    let err = vm.merge_cells("sheet1", 1, 3, 2, 5).unwrap_err(); // C1:E2 overlaps
    assert!(err.contains("overlap"), "{:?}", err);
    assert_eq!(vm.xl.merged_ranges.get("sheet1").unwrap().len(), 1); // rejected merge not added
}

#[test]
fn merge_cells_allows_a_non_overlapping_second_merge_on_the_same_sheet() {
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4))); // B1:D1
    vm.merge_cells("sheet1", 3, 1, 3, 2).unwrap(); // A3:B3, no overlap
    assert_eq!(
        vm.xl.merged_ranges.get("sheet1").unwrap(),
        &vec![((1, 2), (1, 4)), ((3, 1), (3, 2))]
    );
}

#[test]
fn merge_cells_does_not_touch_existing_cell_values_in_the_covered_range() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[vec![Variant::Integer(1), Variant::Integer(2)]],
    );
    vm.merge_cells("sheet1", 1, 1, 1, 2).unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
}

#[test]
fn unmerge_cells_removes_an_exact_match() {
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4))); // B1:D1
    vm.unmerge_cells("sheet1", 1, 2, 1, 4).unwrap();
    assert!(vm.xl.merged_ranges.get("sheet1").unwrap().is_empty());
}

#[test]
fn unmerge_cells_errors_on_no_match_instead_of_silently_no_opping() {
    let mut vm = Vm::new();
    let err = vm.unmerge_cells("sheet1", 1, 1, 1, 2).unwrap_err();
    assert!(err.contains("no merge found"), "{:?}", err);
}

#[test]
fn unmerge_cells_errors_on_a_partial_overlap_that_is_not_an_exact_match() {
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4))); // B1:D1
    let err = vm.unmerge_cells("sheet1", 1, 2, 1, 3).unwrap_err(); // B1:C1, not exact
    assert!(err.contains("no merge found"), "{:?}", err);
    assert_eq!(vm.xl.merged_ranges.get("sheet1").unwrap().len(), 1); // original merge untouched
}

// ── Milestone B7b: hidden row/column metadata foundation ────────────────

#[test]
fn populate_from_sheets_threads_hidden_rows_and_columns_into_the_vm() {
    // Mixed-case "Input" confirms `sheet_visibility` is keyed lowercase,
    // same as `merged_ranges`/`active_sheet`/`sheets`.
    let mut cells = std::collections::HashMap::new();
    cells.insert((1, 1), SheetCell::Integer(1));
    let sheets = vec![WorkbookSheet {
        name: "Input".to_string(),
        cells,
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: vec![(3, 5)],
        hidden_columns: vec![(2, 2)],
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);

    let prog = parser::parse("Sub MySub()\n    Range(\"A1:C10\").Copy\nEnd Sub\n").unwrap();
    vm.run_sub(&prog, "mysub").unwrap();

    let obs = vm
        .hidden_cells_observation()
        .expect("should observe hidden rows/columns overlapping the copy");
    assert_eq!(obs.sheet, "input");
    assert_eq!(obs.address, "A1:C10");
    assert_eq!(obs.rows, 10);
    assert_eq!(obs.columns, 3);
    assert_eq!(obs.hidden_rows, vec![Interval { start: 3, end: 5 }]);
    assert_eq!(obs.hidden_columns, vec![Interval { start: 2, end: 2 }]);
    assert_eq!(obs.total_cells, 30);
    // (10 rows - 3 hidden) * (3 cols - 1 hidden) = 7 * 2 = 14.
    assert_eq!(obs.visible_cells, 14);
}

#[test]
fn hidden_cells_observation_is_none_for_a_multi_area_copy() {
    let mut cells = std::collections::HashMap::new();
    cells.insert((1, 1), SheetCell::Integer(1));
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells,
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: vec![(3, 5)],
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);

    let prog = parser::parse("Sub MySub()\n    Range(\"A1:A10,C1:C10\").Copy\nEnd Sub\n").unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.hidden_cells_observation(), None);
}

#[test]
fn hidden_cells_observation_is_none_when_no_hidden_interval_overlaps_the_range() {
    let mut cells = std::collections::HashMap::new();
    cells.insert((1, 1), SheetCell::Integer(1));
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells,
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: vec![(50, 60)],
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);

    let prog = parser::parse("Sub MySub()\n    Range(\"A1:C10\").Copy\nEnd Sub\n").unwrap();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.hidden_cells_observation(), None);
}

#[test]
fn hidden_cells_observation_is_none_when_nothing_was_copied() {
    assert_eq!(Vm::new().hidden_cells_observation(), None);
}

// ── P2: hidden row/col read/write ────────────────────────────────────────

fn vm_with_hidden_rows(sheet: &str, hidden_rows: Vec<Interval>) -> Vm {
    let mut vm = Vm::new();
    vm.xl.sheet_visibility.insert(
        sheet.to_string(),
        SheetVisibility {
            hidden_rows,
            hidden_columns: Vec::new(),
        },
    );
    vm
}

fn vm_with_hidden_columns(sheet: &str, hidden_columns: Vec<Interval>) -> Vm {
    let mut vm = Vm::new();
    vm.xl.sheet_visibility.insert(
        sheet.to_string(),
        SheetVisibility {
            hidden_rows: Vec::new(),
            hidden_columns,
        },
    );
    vm
}

#[test]
fn hidden_rows_on_sheet_is_empty_for_a_sheet_with_no_hidden_rows() {
    assert_eq!(Vm::new().hidden_rows_on_sheet("sheet1"), Vec::<u32>::new());
}

#[test]
fn hidden_rows_on_sheet_flattens_intervals_into_sorted_individual_row_numbers() {
    let vm = vm_with_hidden_rows(
        "sheet1",
        vec![Interval { start: 7, end: 7 }, Interval { start: 1, end: 3 }],
    );
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![1, 2, 3, 7]);
}

#[test]
fn set_row_hidden_true_on_an_unhidden_row_adds_a_new_single_unit_interval() {
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 5, true);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows,
        vec![Interval { start: 5, end: 5 }]
    );
}

#[test]
fn set_row_hidden_true_on_an_already_hidden_row_is_a_no_op_not_a_duplicate() {
    let mut vm = vm_with_hidden_rows("sheet1", vec![Interval { start: 1, end: 10 }]);
    vm.set_row_hidden_on_sheet("sheet1", 5, true);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows,
        vec![Interval { start: 1, end: 10 }]
    );
}

#[test]
fn set_row_hidden_false_removes_a_single_unit_interval_entirely() {
    let mut vm = vm_with_hidden_rows("sheet1", vec![Interval { start: 5, end: 5 }]);
    vm.set_row_hidden_on_sheet("sheet1", 5, false);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows,
        vec![]
    );
}

#[test]
fn set_row_hidden_false_splits_a_multi_unit_interval_at_the_start() {
    let mut vm = vm_with_hidden_rows("sheet1", vec![Interval { start: 1, end: 10 }]);
    vm.set_row_hidden_on_sheet("sheet1", 1, false);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows,
        vec![Interval { start: 2, end: 10 }]
    );
}

#[test]
fn set_row_hidden_false_splits_a_multi_unit_interval_at_the_end() {
    let mut vm = vm_with_hidden_rows("sheet1", vec![Interval { start: 1, end: 10 }]);
    vm.set_row_hidden_on_sheet("sheet1", 10, false);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows,
        vec![Interval { start: 1, end: 9 }]
    );
}

#[test]
fn set_row_hidden_false_splits_a_multi_unit_interval_in_the_middle() {
    let mut vm = vm_with_hidden_rows("sheet1", vec![Interval { start: 1, end: 10 }]);
    vm.set_row_hidden_on_sheet("sheet1", 5, false);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_rows,
        vec![
            Interval { start: 1, end: 4 },
            Interval { start: 6, end: 10 }
        ]
    );
}

#[test]
fn set_row_hidden_false_on_an_already_visible_row_does_not_create_a_stray_sheet_visibility_entry() {
    let mut vm = Vm::new();
    vm.set_row_hidden_on_sheet("sheet1", 5, false);
    assert!(!vm.xl.sheet_visibility.contains_key("sheet1"));
}

#[test]
fn set_row_hidden_on_sheet_does_not_affect_a_different_sheet_or_change_active_sheet() {
    let mut vm = Vm::new(); // active sheet is "sheet1"
    vm.set_row_hidden_on_sheet("other", 5, true);
    assert_eq!(vm.active_sheet, "sheet1");
    assert!(!vm.xl.sheet_visibility.contains_key("sheet1"));
    assert_eq!(vm.hidden_rows_on_sheet("other"), vec![5]);
}

#[test]
fn hidden_columns_on_sheet_flattens_intervals_into_sorted_individual_col_numbers() {
    let vm = vm_with_hidden_columns(
        "sheet1",
        vec![Interval { start: 7, end: 7 }, Interval { start: 1, end: 3 }],
    );
    assert_eq!(vm.hidden_columns_on_sheet("sheet1"), vec![1, 2, 3, 7]);
}

#[test]
fn set_column_hidden_true_on_an_already_hidden_column_is_a_no_op_not_a_duplicate() {
    let mut vm = vm_with_hidden_columns("sheet1", vec![Interval { start: 1, end: 10 }]);
    vm.set_column_hidden_on_sheet("sheet1", 5, true);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_columns,
        vec![Interval { start: 1, end: 10 }]
    );
}

#[test]
fn set_column_hidden_false_splits_a_multi_unit_interval_in_the_middle() {
    let mut vm = vm_with_hidden_columns("sheet1", vec![Interval { start: 1, end: 10 }]);
    vm.set_column_hidden_on_sheet("sheet1", 5, false);
    assert_eq!(
        vm.xl.sheet_visibility.get("sheet1").unwrap().hidden_columns,
        vec![
            Interval { start: 1, end: 4 },
            Interval { start: 6, end: 10 }
        ]
    );
}

#[test]
fn set_column_hidden_false_on_an_already_visible_column_does_not_create_a_stray_sheet_visibility_entry()
 {
    let mut vm = Vm::new();
    vm.set_column_hidden_on_sheet("sheet1", 5, false);
    assert!(!vm.xl.sheet_visibility.contains_key("sheet1"));
}

// ── Phase 2C: Mod / \ / ^ / infix And Or Xor Not ─────────────────────────

#[test]
fn mod_operator_computes_modulus() {
    let vm = run("Sub MySub()\n    a = 7 Mod 3\n    b = -7 Mod 3\n    c = 7 Mod -3\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(1));
    // Result sign follows the dividend (left operand), same as Rust's `%`.
    assert_eq!(vm.variables["b"], Variant::Integer(-1));
    assert_eq!(vm.variables["c"], Variant::Integer(1));
}

#[test]
fn intdiv_operator_truncates_toward_zero() {
    let vm = run("Sub MySub()\n    a = 7 \\ 2\n    b = -7 \\ 2\n    c = 2 \\ 3\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(3));
    assert_eq!(vm.variables["b"], Variant::Integer(-3)); // truncated, not floored (-4)
    assert_eq!(vm.variables["c"], Variant::Integer(0));
}

#[test]
fn intdiv_and_mod_round_fractional_operands_half_to_even_first() {
    // 0.5 rounds to 0 (nearest even), not 1 — so `5 \ 0.5` is `5 \ 0`.
    let prog = parser::parse("Sub MySub()\n    Cells(1, 1).Value = 5 \\ 0.5\nEnd Sub\n").unwrap();
    assert!(Vm::new().run_sub(&prog, "mysub").is_err());
    // 2.5 rounds to 2 (nearest even), not 3.
    let vm = run("Sub MySub()\n    a = 2.5 \\ 4\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(0));
}

#[test]
fn pow_operator_computes_exponentiation() {
    let vm = run("Sub MySub()\n    a = 2 ^ 3\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(8));
}

#[test]
fn pow_binds_tighter_than_unary_minus() {
    // -2 ^ 2 is -(2 ^ 2) = -4, not (-2) ^ 2 = 4.
    let vm = run("Sub MySub()\n    a = -2 ^ 2\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(-4));
}

#[test]
fn pow_accepts_a_negative_exponent() {
    let vm = run("Sub MySub()\n    a = 2 ^ -1\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Float(0.5));
}

#[test]
fn pow_is_left_associative() {
    // 2 ^ 3 ^ 2 is (2 ^ 3) ^ 2 = 64, not 2 ^ (3 ^ 2) = 512.
    let vm = run("Sub MySub()\n    a = 2 ^ 3 ^ 2\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(64));
}

#[test]
fn full_precedence_chain_matches_real_vba() {
    // 2 + 3 * 2 ^ 2 = 2 + 3*4 = 2 + 12 = 14 (not 20, not 100).
    let vm = run("Sub MySub()\n    a = 2 + 3 * 2 ^ 2\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(14));
}

#[test]
fn infix_and_or_xor_compute_boolean_logic() {
    let vm = run(
        "Sub MySub()\n    a = True And False\n    b = True Or False\n    c = True Xor True\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Boolean(false));
    assert_eq!(vm.variables["b"], Variant::Boolean(true));
    assert_eq!(vm.variables["c"], Variant::Boolean(false));
}

#[test]
fn and_or_xor_do_numeric_bitwise_math_on_non_boolean_operands() {
    let vm = run("Sub MySub()\n    a = 6 And 3\n    b = 6 Or 1\n    c = 5 Xor 1\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Integer(2));
    assert_eq!(vm.variables["b"], Variant::Integer(7));
    assert_eq!(vm.variables["c"], Variant::Integer(4));
}

#[test]
fn not_binds_looser_than_comparison_and_tighter_than_and() {
    // `Not a And b` is `(Not a) And b`, not `Not (a And b)`.
    let vm =
        run("Sub MySub()\n    a = Not False And True\n    b = Not (False And True)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(true));
    // `Not x = y` is `Not (x = y)`, not `(Not x) = y`.
    let vm2 = run("Sub MySub()\n    a = Not 1 = 2\nEnd Sub\n");
    assert_eq!(vm2.variables["a"], Variant::Boolean(true)); // Not(1=2) = Not(False) = True
}

#[test]
fn if_not_condition_works() {
    let vm = run(
        "Sub MySub()\n    x = False\n    If Not x Then\n        a = 1\n    Else\n        a = 2\n    End If\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Integer(1));
}

#[test]
fn or_binds_looser_than_and() {
    // a Or b And c is a Or (b And c), not (a Or b) And c.
    let vm = run("Sub MySub()\n    a = True Or False And False\nEnd Sub\n");
    // True Or (False And False) = True Or False = True.
    // (True Or False) And False would be False — this distinguishes them.
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
}

#[test]
fn parenthesized_expression_supports_and_or_xor() {
    let vm = run("Sub MySub()\n    a = (True And False) Or True\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
}

#[test]
fn concat_binds_looser_than_plus_minus() {
    // "x" & 1 + 2 is "x" & (1 + 2) = "x3", not ("x" & 1) + 2. Previously
    // `&` was folded into the same precedence tier as `+`/`-`
    // (equal precedence, left-to-right), which would have given the
    // latter (and likely a runtime type error, since "x1" + 2 isn't
    // valid VBA arithmetic).
    let vm = run("Sub MySub()\n    a = \"x\" & 1 + 2\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Str("x3".into()));
}

#[test]
fn range_value_write_with_and_or_mod_intdiv_pow_all_parse_and_execute() {
    // The exact constructs the integration review found broken at parse
    // time — confirms they now reach the VM and produce real values, not
    // just "doesn't error".
    let vm = run(
        "Sub MySub()\n    Range(\"A1\").Value = 2 Mod 3\n    Range(\"A2\").Value = 7 \\ 3\n    Range(\"A3\").Value = 2 ^ 3\n    Range(\"A4\").Value = True And False\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(3, 1), Variant::Integer(8));
    assert_eq!(vm.get_cell(4, 1), Variant::Boolean(false));
}

// ── Phase 2C: With Range(...) ─────────────────────────────────────────────

#[test]
fn with_range_bare_value_reads_and_writes_the_with_target() {
    let vm = run(
        "Sub MySub()\n    Cells(1, 1).Value = 5\n    With Range(\"A1\")\n        .Value = .Value + 1000\n    End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1005));
}

#[test]
fn with_range_bare_value_write_alone() {
    let vm =
        run("Sub MySub()\n    With Range(\"B2\")\n        .Value = 42\n    End With\nEnd Sub\n");
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(42));
}

#[test]
fn with_range_nested_range_reference_still_works() {
    // A nested `.Range(...)`/`.Cells(...)` inside a `With Range(...)`
    // body is its own independent reference, not the With's own target
    // — same convention `parse_with_dot_stmt` already used for
    // `With Sheets(...)`.
    let vm = run(
        "Sub MySub()\n    With Range(\"A1\")\n        .Value = 1\n        .Range(\"B1\").Value = 2\n    End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
}

// ── Phase 2C items 7/8: Set ws = ActiveSheet / Set wb = ThisWorkbook ─────

#[test]
fn set_ws_activesheet_then_range_and_cells_write_and_read() {
    // Previously a silent no-op (see `Stmt::Set`'s old comment) — `ws`
    // would stay unset, and `ws.Cells(...)`/`ws.Range(...)` wouldn't
    // even parse to anything meaningful. Both write and read now
    // actually reach the sheet.
    let vm = run(
        "Sub MySub()\n    Set ws = ActiveSheet\n    ws.Cells(1, 1).Value = 5\n    ws.Range(\"B2\").Value = 9\n    x = ws.Cells(1, 1).Value\n    y = ws.Range(\"B2\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(5));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(9));
    assert_eq!(vm.variables["x"], Variant::Integer(5));
    assert_eq!(vm.variables["y"], Variant::Integer(9));
}

#[test]
fn set_ws_activesheet_captures_a_snapshot_not_a_dynamic_reference() {
    // Real VBA's `Set` fixes a Worksheet reference's identity at
    // assignment time — unlike the bare `ActiveSheet` keyword itself
    // (dynamic; see `activesheet_tracks_the_active_sheet_after_it_
    // changes`), `ws` must keep pointing at Sheet2 even after the
    // active sheet reverts to Sheet1 when the `With` block ends.
    let vm = run(
        "Sub MySub()\n    With Sheets(\"Sheet2\")\n        Set ws = ActiveSheet\n    End With\n    ws.Cells(1, 1).Value = 42\nEnd Sub\n",
    );
    let cell = vm
        .get_sheet_cells("sheet2")
        .and_then(|s| s.get(&(1, 1)))
        .map(|c| c.value.clone());
    assert_eq!(cell, Some(Variant::Integer(42)));
    // And Sheet1 (still the active sheet) is untouched.
    assert_eq!(vm.get_cell(1, 1), Variant::Empty);
}

#[test]
fn qualified_cell_write_invalidates_formula_on_the_target_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    vm.active_sheet = "data".to_string();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    vm.set_cell_formula(1, 2, "=A1+1").unwrap();

    let program =
        parser::parse("Sub MySub()\n    Sheets(\"Data\").Cells(1, 1).Value = 7\nEnd Sub\n")
            .unwrap();
    vm.active_sheet = "sheet1".to_string();
    vm.run_sub(&program, "MySub").unwrap();
    vm.active_sheet = "data".to_string();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
    assert_eq!(vm.active_sheet, "data");
}

#[test]
fn set_wb_thisworkbook_then_worksheets_write_targets_the_named_sheet() {
    let vm = run(
        "Sub MySub()\n    Set wb = ThisWorkbook\n    wb.Worksheets(\"Data\").Cells(2, 3).Value = 77\nEnd Sub\n",
    );
    let cell = vm
        .get_sheet_cells("data")
        .and_then(|s| s.get(&(2, 3)))
        .map(|c| c.value.clone());
    assert_eq!(cell, Some(Variant::Integer(77)));
}

#[test]
fn set_wb_activeworkbook_then_sheets_read() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Data\").Cells(1, 1).Value = 42\n    Set wb = ActiveWorkbook\n    x = wb.Sheets(\"Data\").Range(\"A1\").Value\nEnd Sub\n",
    );
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

// ── Built-in VBA Collection ─────────────────────────────────────────────

#[test]
fn collection_supports_one_based_items_keys_ordering_remove_and_for_each() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim items As New Collection\n",
        "    items.Add 20, \"middle\"\n",
        "    items.Add Item:=10, Key:=\"first\", Before:=1\n",
        "    items.Add Item:=30, Key:=\"last\", After:=\"middle\"\n",
        "    beforeCount = items.Count\n",
        "    firstValue = items(1)\n",
        "    keyedValue = items.Item(\"MIDDLE\")\n",
        "    total = 0\n",
        "    For Each item In items\n",
        "        total = total + item\n",
        "    Next item\n",
        "    items.Remove \"middle\"\n",
        "    afterCount = items.Count\n",
        "    newSecond = items.Item(2)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["beforecount"], Variant::Integer(3));
    assert_eq!(vm.variables["firstvalue"], Variant::Integer(10));
    assert_eq!(vm.variables["keyedvalue"], Variant::Integer(20));
    assert_eq!(vm.variables["total"], Variant::Integer(60));
    assert_eq!(vm.variables["aftercount"], Variant::Integer(2));
    assert_eq!(vm.variables["newsecond"], Variant::Integer(30));
}

#[test]
fn dictionary_supports_new_add_exists_item_count_removeall_and_keys() {
    let code = "Sub MySub()\n\
                Dim d As New Scripting.Dictionary\n\
                d.Add \"A\", 10\n\
                d.Add \"B\", 20\n\
                a = d(\"A\")\n\
                b = d.Item(\"B\")\n\
                e = d.Exists(\"a\")\n\
                n = d.Count\n\
                For Each k In d.Keys\n\
                    last = k\n\
                Next k\n\
                d.Remove \"A\"\n\
                after_remove = d.Count\n\
                d.RemoveAll\n\
                after_clear = d.Count\n\
            End Sub\n";
    let prog = parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    assert_eq!(vm.variables["a"], Variant::Integer(10));
    assert_eq!(vm.variables["b"], Variant::Integer(20));
    assert_eq!(vm.variables["e"], Variant::Boolean(false));
    assert_eq!(vm.variables["n"], Variant::Integer(2));
    assert_eq!(vm.variables["last"], Variant::Str("B".into()));
    assert_eq!(vm.variables["after_remove"], Variant::Integer(1));
    assert_eq!(vm.variables["after_clear"], Variant::Integer(0));
}

#[test]
fn dictionary_text_compare_mode_is_case_insensitive_and_locked_after_add() {
    let vm = run("Sub MySub()\n\
                Set d = New Scripting.Dictionary\n\
                d.CompareMode = 1\n\
                d.Add \"Key\", 7\n\
                value = d(\"kEy\")\n\
                exists = d.Exists(\"KEY\")\n\
            End Sub\n");
    assert_eq!(vm.variables["value"], Variant::Integer(7));
    assert_eq!(vm.variables["exists"], Variant::Boolean(true));
}

#[test]
fn dictionary_item_assignment_updates_or_adds_by_key() {
    let vm = run("Sub MySub()\n\
                Set d = New Scripting.Dictionary\n\
                d.CompareMode = 1\n\
                d.Add \"Key\", 1\n\
                d(\"Key\") = 2\n\
                d(\"New\") = 3\n\
                updated = d(\"key\")\n\
                added = d(\"New\")\n\
                n = d.Count\n\
            End Sub\n");
    assert_eq!(vm.variables["updated"], Variant::Integer(2));
    assert_eq!(vm.variables["added"], Variant::Integer(3));
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

#[test]
fn dictionary_keeps_numeric_and_string_keys_distinct() {
    let vm = run("Sub MySub()\n\
                Set d = New Scripting.Dictionary\n\
                d.Add 1, \"numeric\"\n\
                d.Add \"1\", \"text\"\n\
                numeric_value = d(1)\n\
                text_value = d(\"1\")\n\
                n = d.Count\n\
            End Sub\n");
    assert_eq!(
        vm.variables["numeric_value"],
        Variant::Str("numeric".into())
    );
    assert_eq!(vm.variables["text_value"], Variant::Str("text".into()));
    assert_eq!(vm.variables["n"], Variant::Integer(2));
}

#[test]
fn dictionary_items_are_iterable_as_a_value_snapshot() {
    let vm = run("Sub MySub()\n\
                Set d = New Scripting.Dictionary\n\
                d.Add \"a\", 10\n\
                d.Add \"b\", 20\n\
                total = 0\n\
                For Each item In d.Items\n\
                    total = total + item\n\
                    d(item) = 99\n\
                Next item\n\
            End Sub\n");
    assert_eq!(vm.variables["total"], Variant::Integer(30));
}

#[test]
fn collection_and_dictionary_key_iteration_use_start_snapshot_when_mutated() {
    let vm = run("Sub MySub()\n\
                Set items = New Collection\n\
                items.Add 1, \"one\"\n\
                items.Add 2, \"two\"\n\
                For Each item In items\n\
                    items.Add 9\n\
                Next item\n\
                collection_count = items.Count\n\
                Set d = New Scripting.Dictionary\n\
                d.Add \"a\", 1\n\
                d.Add \"b\", 2\n\
                For Each key In d.Keys\n\
                    d(key & \"_new\") = 3\n\
                Next key\n\
                dictionary_count = d.Count\n\
            End Sub\n");
    assert_eq!(vm.variables["collection_count"], Variant::Integer(4));
    assert_eq!(vm.variables["dictionary_count"], Variant::Integer(4));
}

#[test]
fn range_value2_reads_and_writes_like_value_without_dropping_errors() {
    let mut vm = run("Sub MySub()\n\
                Range(\"A1:B2\").Value2 = 7\n\
            End Sub\n");
    vm.set_cell_value(2, 2, Variant::Error(ExcelError::NA))
        .unwrap();
    let prog = parser::parse(
        "Sub MySub()\n\
                scalar = Range(\"A1\").Value2\n\
                matrix = Range(\"A1:B2\").Value2\n\
                error = Range(\"B2\").Value2\n\
            End Sub\n",
    )
    .unwrap();
    vm.run_sub(&prog, "MySub").unwrap();
    assert_eq!(vm.variables["scalar"], Variant::Integer(7));
    assert_eq!(
        vm.variables["matrix"],
        range_value_array(
            2,
            2,
            vec![
                Variant::Integer(7),
                Variant::Integer(7),
                Variant::Integer(7),
                Variant::Error(ExcelError::NA),
            ]
        )
    );
    assert_eq!(vm.variables["error"], Variant::Error(ExcelError::NA));
}

#[test]
fn range_value2_array_transfer_preserves_empty_and_error_variants() {
    let program = parser::parse(
        "Sub Setup()\n    Range(\"D1:E2\").Value2 = 7\nEnd Sub\n\
             Sub CopyValues()\n    Range(\"A1:B2\").Value2 = Range(\"D1:E2\").Value2\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Setup").unwrap();
    vm.set_cell_value(1, 4, Variant::Error(ExcelError::NA))
        .unwrap();
    vm.set_cell_value(2, 5, Variant::Empty).unwrap();
    vm.run_sub(&program, "CopyValues").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Error(ExcelError::NA));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(7));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(2, 2), Variant::Empty);
}

#[test]
fn collection_aliases_share_mutations_and_clearing_one_alias_keeps_the_other_live() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set a = New Collection\n",
        "    Set b = a\n",
        "    b.Add 42, \"answer\"\n",
        "    seenThroughA = a.Item(\"answer\")\n",
        "    Set a = Nothing\n",
        "    stillLive = b.Count\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["seenthrougha"], Variant::Integer(42));
    assert_eq!(vm.variables["stilllive"], Variant::Integer(1));
    assert_eq!(vm.vba.collections.len(), 1);
}

#[test]
fn dim_as_collection_starts_as_nothing() {
    let vm = run("Sub MySub()\n    Dim items As Collection\n    x = (items Is Nothing)\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Boolean(true));
    assert_eq!(
        vm.vba.object_variables.get("items"),
        Some(&ObjectRef::Nothing)
    );
}

#[test]
fn collection_duplicate_key_reports_vba_error_457() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim items As New Collection\n",
        "    items.Add 1, \"same\"\n",
        "    On Error Resume Next\n",
        "    items.Add 2, \"SAME\"\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(457));
}

#[test]
fn collection_uses_the_array_element_resource_budget() {
    let prog = parser::parse(concat!(
        "Sub MySub()\n",
        "    Dim items As New Collection\n",
        "    items.Add 1\n",
        "    items.Add 2\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.max_array_elements = Some(1);
    assert_eq!(
        vm.run_sub(&prog, "mysub").unwrap_err(),
        "BUDGET: VBA Collection element limit exceeded (2; maximum is 1)"
    );
}

#[test]
fn collection_invalid_index_reports_vba_error_5() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Dim items As New Collection\n",
        "    items.Add 1\n",
        "    On Error Resume Next\n",
        "    x = items.Item(0)\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["n"], Variant::Integer(5));
}

#[test]
fn collection_last_alias_reassignment_reclaims_storage() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set items = New Collection\n",
        "    items.Add 1\n",
        "    Set items = Nothing\n",
        "End Sub\n",
    ));
    assert!(vm.vba.collections.is_empty());
}

#[test]
fn collection_storage_is_isolated_by_vm_fork() {
    let vm = run(concat!(
        "Public items As Collection\n",
        "Sub MySub()\n",
        "    Set items = New Collection\n",
        "    items.Add 1\n",
        "End Sub\n",
    ));
    let mut fork = vm.fork();
    let add = parser::parse("Public items As Collection\nSub AddOne()\n    items.Add 2\nEnd Sub\n")
        .unwrap();
    fork.run_sub(&add, "addone").unwrap();

    let id = vm.collection_id("items").unwrap();
    let fork_id = fork.collection_id("items").unwrap();
    assert_eq!(vm.vba.collections[&id].items.len(), 1);
    assert_eq!(fork.vba.collections[&fork_id].items.len(), 2);
}

#[test]
fn collection_object_item_preserves_range_identity_for_set_retrieval() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"A1\").Value = 10\n",
        "    Set source = Range(\"A1\")\n",
        "    Set items = New Collection\n",
        "    items.Add source, \"cell\"\n",
        "    Set fetched = items.Item(\"CELL\")\n",
        "    fetched.Value = 42\n",
        "    result = source.Value\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(42));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(42));
}

#[test]
fn call_collection_add_and_remove_preserve_named_argument_semantics() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set items = New Collection\n",
        "    Call items.Add(Item:=10, Key:=\"ten\")\n",
        "    Call items.Add(Item:=20, Before:=1)\n",
        "    first = items.Item(1)\n",
        "    keyed = items.Item(\"TEN\")\n",
        "    Call items.Remove(1)\n",
        "    count = items.Count\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["first"], Variant::Integer(20));
    assert_eq!(vm.variables["keyed"], Variant::Integer(10));
    assert_eq!(vm.variables["count"], Variant::Integer(1));
}

#[test]
fn collection_can_hold_another_collection_after_the_original_alias_is_cleared() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set child = New Collection\n",
        "    child.Add 7\n",
        "    Set parent = New Collection\n",
        "    parent.Add child, \"nested\"\n",
        "    Set child = Nothing\n",
        "    Set fetched = parent(\"NESTED\")\n",
        "    fetched.Add 8\n",
        "    result = fetched.Count\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(2));
    assert_eq!(vm.vba.collections.len(), 2);
}

#[test]
fn collection_for_each_binds_object_items_as_live_object_variables() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"A1\").Value = 3\n",
        "    Range(\"A2\").Value = 4\n",
        "    Set first = Range(\"A1\")\n",
        "    Set second = Range(\"A2\")\n",
        "    Set items = New Collection\n",
        "    items.Add first\n",
        "    items.Add second\n",
        "    total = 0\n",
        "    For Each item In items\n",
        "        total = total + item.Value\n",
        "        item.Value = item.Value * 10\n",
        "    Next item\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["total"], Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(30));
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(40));
}

#[test]
fn with_collection_supports_value_and_object_members() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"B2\").Value = 5\n",
        "    Set cell = Range(\"B2\")\n",
        "    Set items = New Collection\n",
        "    With items\n",
        "        .Add 10, \"ten\"\n",
        "        .Add cell, \"cell\"\n",
        "        beforeCount = .Count\n",
        "        valueItem = .Item(\"TEN\")\n",
        "        Set fetched = .Item(\"CELL\")\n",
        "        fetched.Value = 9\n",
        "        .Remove \"ten\"\n",
        "        afterCount = .Count\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["beforecount"], Variant::Integer(2));
    assert_eq!(vm.variables["valueitem"], Variant::Integer(10));
    assert_eq!(vm.variables["aftercount"], Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(9));
}

#[test]
fn collection_object_item_can_be_used_as_a_direct_with_target() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set child = New Collection\n",
        "    child.Add 1\n",
        "    Set parent = New Collection\n",
        "    parent.Add child\n",
        "    With parent.Item(1)\n",
        "        .Add 2\n",
        "        result = .Count\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(2));
}

#[test]
fn collection_object_item_can_be_forwarded_without_losing_identity() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set cell = Range(\"C3\")\n",
        "    Set source = New Collection\n",
        "    source.Add cell\n",
        "    Set destination = New Collection\n",
        "    destination.Add source.Item(1)\n",
        "    Set fetched = destination.Item(1)\n",
        "    fetched.Value = 73\n",
        "    result = cell.Value\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(73));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(73));
}

#[test]
fn collection_default_item_can_be_used_as_a_direct_with_target() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set child = New Collection\n",
        "    child.Add 1\n",
        "    Set parent = New Collection\n",
        "    parent.Add child\n",
        "    With parent(1)\n",
        "        .Add 2\n",
        "        result = .Count\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["result"], Variant::Integer(2));
}

fn counter_class_program() -> Program {
    parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "BEGIN\n",
        "  MultiUse = -1\n",
        "END\n",
        "Attribute VB_Name = \"Counter\"\n",
        "Option Explicit\n",
        "Private total As Long\n",
        "Private Sub Class_Initialize()\n",
        "    total = 10\n",
        "End Sub\n",
        "Public Sub Add(value)\n",
        "    total = total + value\n",
        "End Sub\n",
        "Public Sub Increment(value)\n",
        "    Call Add(value)\n",
        "End Sub\n",
        "Public Function Current()\n",
        "    Current = total\n",
        "End Function\n",
        "Public Sub ExportSelf()\n",
        "    Set exported = Me\n",
        "End Sub\n",
    ))
    .unwrap()
}

#[test]
fn class_instance_methods_with_and_collection_preserve_identity() {
    let main = parser::parse(concat!(
        "Attribute VB_Name = \"MainModule\"\n",
        "Public exported As Counter\n",
        "Sub Main()\n",
        "    Dim item As New Counter\n",
        "    Call item.Add(2)\n",
        "    item.Increment 3\n",
        "    initialized = item.Current()\n",
        "    Set items = New Collection\n",
        "    Call items.Add(item, \"counter\")\n",
        "    Set item = Nothing\n",
        "    For Each entry In items\n",
        "        iterated = entry.Current()\n",
        "    Next entry\n",
        "    With items.Item(\"COUNTER\")\n",
        "        .Add 4\n",
        "        inside = .Current()\n",
        "    End With\n",
        "    Set fetched = items.Item(\"COUNTER\")\n",
        "    Call fetched.ExportSelf\n",
        "    Set fetched = Nothing\n",
        "    result = exported.Current()\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("mainmodule".to_string(), main),
        ("counter".to_string(), counter_class_program()),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["initialized"], Variant::Integer(15));
    assert_eq!(vm.variables["iterated"], Variant::Integer(15));
    assert_eq!(vm.variables["inside"], Variant::Integer(19));
    assert_eq!(vm.variables["result"], Variant::Integer(19));
    assert_eq!(vm.vba.class_instances.len(), 1);
}

#[test]
fn class_instance_is_reclaimed_after_collection_and_alias_release() {
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Set item = New Counter\n",
        "    Set items = New Collection\n",
        "    items.Add item\n",
        "    Set item = Nothing\n",
        "    items.Remove 1\n",
        "    Set items = Nothing\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("mainmodule".to_string(), main),
        ("counter".to_string(), counter_class_program()),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert!(vm.vba.class_instances.is_empty());
    assert!(vm.vba.collections.is_empty());
}

#[test]
fn class_methods_do_not_collide_with_standard_module_procedures() {
    let main = parser::parse(concat!(
        "Sub Add(value)\n",
        "    Cells(1, 1).Value = value\n",
        "End Sub\n",
        "Sub Main()\n",
        "    Set item = New Counter\n",
        "    item.Add 5\n",
        "    Call Add(7)\n",
        "    classValue = item.Current()\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("mainmodule".to_string(), main),
        ("counter".to_string(), counter_class_program()),
    ];
    assert!(parser::find_cross_module_sub_collisions(&modules).is_empty());
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.variables["classvalue"], Variant::Integer(15));
}

#[test]
fn declared_but_unset_class_variable_raises_error_91() {
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim item As Counter\n",
        "    On Error Resume Next\n",
        "    Call item.Increment(1)\n",
        "    number = Err.Number\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("mainmodule".to_string(), main),
        ("counter".to_string(), counter_class_program()),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["number"], Variant::Integer(91));
}

#[test]
fn with_keeps_collection_live_after_its_variable_is_cleared_then_reclaims_it() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set items = New Collection\n",
        "    With items\n",
        "        .Add 1\n",
        "        Set items = Nothing\n",
        "        observed = .Count\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["observed"], Variant::Integer(1));
    assert!(vm.vba.collections.is_empty());
}

#[test]
fn unreachable_self_referential_collection_cycle_is_reclaimed() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set items = New Collection\n",
        "    items.Add items\n",
        "    Set items = Nothing\n",
        "End Sub\n",
    ));
    assert!(vm.vba.collections.is_empty());
}

#[test]
fn set_from_scalar_collection_item_reports_object_required_error_424() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Set items = New Collection\n",
        "    items.Add 1\n",
        "    On Error Resume Next\n",
        "    Set fetched = items(1)\n",
        "    number = Err.Number\n",
        "End Sub\n",
    ));
    assert_eq!(vm.variables["number"], Variant::Integer(424));
}

// ── ObjectRef::Nothing — unset / cleared object variables ───────────────

#[test]
fn strconv_width_and_kana_conversions() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    a = StrConv(\"abcｱｶﾞ\", vbWide)\n",
        "    b = StrConv(\"ＡＢＣアガ\", vbNarrow)\n",
        "    c = StrConv(\"ひらがな\", vbKatakana)\n",
        "    d = StrConv(\"カタカナ\", vbHiragana)\n",
        "    e = StrConv(\"ｶﾀｶﾅ\", vbHiragana + vbWide)\n",
        "    f = StrConv(\"ａｂｃ\", vbUpperCase + vbNarrow)\n",
        "    g = LenB(\"あいう\")\n",
        "    h = Len(\"𠮷\")\n",
        "    i = Format(45000, \"aaaa\")\n",
        "    j = Format(DateSerial(2019, 5, 1), \"ggge年m月d日(aaa)\")\n",
        "    k = Format(45000.5, \"yyyy/mm/dd hh:nn\")\n",
        "    l = Format(1234, \"[DBNum1]0\")\n",
        "    m = Format(DateSerial(2023, 1, 2), \"Short Date\")\n",
        "End Sub\n",
    ));
    let s = |name: &str| vm.variables[name].clone();
    assert_eq!(s("a"), Variant::Str("ａｂｃアガ".into()));
    assert_eq!(s("b"), Variant::Str("ABCｱｶﾞ".into()));
    assert_eq!(s("c"), Variant::Str("ヒラガナ".into()));
    assert_eq!(s("d"), Variant::Str("かたかな".into()));
    assert_eq!(s("e"), Variant::Str("かたかな".into()));
    assert_eq!(s("f"), Variant::Str("ABC".into()));
    assert_eq!(s("g"), Variant::Integer(6));
    assert_eq!(s("h"), Variant::Integer(2));
    assert_eq!(s("i"), Variant::Str("水曜日".into()));
    assert_eq!(s("j"), Variant::Str("令和1年5月1日(水)".into()));
    assert_eq!(s("k"), Variant::Str("2023/03/15 12:00".into()));
    assert_eq!(s("l"), Variant::Str("千二百三十四".into()));
    assert_eq!(s("m"), Variant::Str("1/2/2023".into()));
}

fn run_err(code: &str) -> String {
    let prog = parser::parse(code).unwrap();
    Vm::new().run_sub(&prog, "mysub").unwrap_err()
}

#[test]
fn dim_as_range_registers_an_unset_object_variable() {
    let vm = run("Sub MySub()\n    Dim r As Range\nEnd Sub\n");
    assert_eq!(vm.vba.object_variables.get("r"), Some(&ObjectRef::Nothing));
}

#[test]
fn standard_module_object_variable_can_qualify_worksheet_and_range() {
    let program = parser::parse(
        "Private ws As Worksheet\n\
             Sub Main()\n\
                 Set ws = ActiveSheet\n\
                 ws.Range(\"A1\").Value = 7\n\
                 result = ws.Range(\"A1\").Value\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(7));
    assert!(matches!(
        vm.vba.module_object_variables.values().next(),
        Some(ObjectRef::Worksheet(_))
    ));
}

#[test]
fn standard_module_object_variable_supports_member_reads_and_persists() {
    let program = parser::parse(
        "Private ws As Worksheet\n\
             Sub Main()\n\
                 If ws Is Nothing Then Set ws = ActiveSheet\n\
                 result = ws.Name\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Str("sheet1".into()));
}

#[test]
fn standard_module_collection_variable_keeps_object_identity() {
    let program = parser::parse(
        "Private items As Collection\n\
             Sub Main()\n\
                 Set items = New Collection\n\
                 items.Add 42\n\
                 result = items.Count\n\
             End Sub\n\
             Sub ContinueWork()\n\
                 items.Add 99\n\
                 result = items.Count\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    vm.run_sub(&program, "ContinueWork").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(2));
}

#[test]
fn standard_module_collection_alias_preserves_identity_across_calls() {
    let program = parser::parse(
        "Private items As Collection\n\
             Sub Main()\n\
                 Set items = New Collection\n\
                 items.Add 1\n\
                 Call AddViaAlias\n\
             End Sub\n\
             Sub AddViaAlias()\n\
                 Set aliasItems = items\n\
                 aliasItems.Add 2\n\
                 Cells(1, 1).Value = items.Count\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
}

#[test]
fn standard_module_dictionary_uses_the_vm_local_adapter() {
    let program = parser::parse(
        "Private d As Scripting.Dictionary\n\
             Sub Main()\n\
                 Set d = New Scripting.Dictionary\n\
                 d.Add \"answer\", 42\n\
                 result = d.Item(\"answer\")\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(42));
}

#[test]
fn standard_module_dictionary_works_inside_with_and_persists() {
    let program = parser::parse(
        "Private d As Scripting.Dictionary\n\
             Sub Main()\n\
                 Set d = New Scripting.Dictionary\n\
                 With d\n\
                     .Add \"answer\", 42\n\
                     result = .Count\n\
                 End With\n\
             End Sub\n\
             Sub ContinueWork()\n\
                 result = d.Item(\"answer\")\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    vm.run_sub(&program, "ContinueWork").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(42));
}

#[test]
fn standard_module_dictionary_alias_preserves_identity_across_calls() {
    let program = parser::parse(
        "Private d As Scripting.Dictionary\n\
             Sub Main()\n\
                 Set d = New Scripting.Dictionary\n\
                 d.Add \"first\", 1\n\
                 Call AddViaAlias\n\
             End Sub\n\
             Sub AddViaAlias()\n\
                 Set aliasD = d\n\
                 aliasD.Add \"second\", 2\n\
                 Cells(1, 1).Value = d.Count\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
}

#[test]
fn standard_module_object_variable_starts_as_nothing() {
    let program = parser::parse(
        "Private ws As Worksheet\n\
             Sub Main()\n\
                 result = ws Is Nothing\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Boolean(true));
}

#[test]
fn member_write_through_a_never_set_object_variable_raises_error_91() {
    assert_eq!(
        run_err("Sub MySub()\n    Dim r As Range\n    r.Value = 5\nEnd Sub\n"),
        OBJECT_NOT_SET
    );
}

#[test]
fn member_read_through_a_never_set_object_variable_raises_error_91() {
    assert_eq!(
        run_err("Sub MySub()\n    Dim r As Range\n    x = r.Value\nEnd Sub\n"),
        OBJECT_NOT_SET
    );
}

#[test]
fn set_nothing_clears_the_reference() {
    assert_eq!(
        run_err(
            "Sub MySub()\n    Dim r As Range\n    Set r = Range(\"A1\")\n    \
                 Set r = Nothing\n    r.Value = 5\nEnd Sub\n"
        ),
        OBJECT_NOT_SET
    );
}

#[test]
fn set_nothing_clears_only_that_variable_not_an_alias() {
    // The alias case: `Set r2 = r` copies the reference into r2's own
    // slot, so clearing r afterwards must leave r2 fully live.
    let vm = run(
        "Sub MySub()\n    Range(\"B1\").Value = 42\n    Dim r As Range\n    \
             Dim r2 As Range\n    Set r = Range(\"B1\")\n    Set r2 = r\n    \
             Set r = Nothing\n    x = r2.Value\nEnd Sub\n",
    );
    assert_eq!(vm.vba.object_variables.get("r"), Some(&ObjectRef::Nothing));
    assert!(matches!(
        vm.vba.object_variables.get("r2"),
        Some(ObjectRef::Range(_))
    ));
    assert_eq!(vm.variables["x"], Variant::Integer(42));
}

#[test]
fn is_nothing_reflects_each_variables_own_state() {
    let vm = run("Sub MySub()\n    Dim r As Range\n    Dim r2 As Range\n    \
             a = (r Is Nothing)\n    Set r = Range(\"A1\")\n    b = (r Is Nothing)\n    \
             Set r2 = r\n    Set r = Nothing\n    c = (r Is Nothing)\n    \
             d = (r2 Is Nothing)\nEnd Sub\n");
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(false));
    assert_eq!(vm.variables["c"], Variant::Boolean(true));
    assert_eq!(vm.variables["d"], Variant::Boolean(false));
}

#[test]
fn a_scalar_variable_never_acquires_object_state() {
    // Scalar (`x = 5`) and object (`Set r = ...`) assignment are
    // genuinely different in VBA and live in different namespaces —
    // Nothing-tracking must not leak into the scalar path.
    let vm = run("Sub MySub()\n    Dim x As Long\n    x = 5\n    x = x + 1\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(6));
    assert!(!vm.vba.object_variables.contains_key("x"));
}

#[test]
fn a_non_object_name_still_auto_creates_a_record_on_field_write() {
    // Only a *registered* object variable may raise error 91. A name
    // that isn't one at all keeps its pre-existing record behavior.
    let vm = run("Sub MySub()\n    p.x = 3\n    y = p.x\nEnd Sub\n");
    assert_eq!(vm.variables["y"], Variant::Integer(3));
}

// ── Runtime With stack ──────────────────────────────────────────────────
// With-target resolution is a runtime mechanism now, not a parse-time
// textual rewrite. These pin the properties only a real runtime stack
// has: a computed target, resolution at arbitrary AST depth, evaluate-
// once-on-entry, and push/pop discipline that survives early exits.

#[test]
fn with_computed_cells_target_resolves_at_runtime() {
    let vm = run(
        "Sub MySub()\n    r = 2\n    c = 3\n    With Cells(r, c)\n        .Value = 42\n    \
             End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(42));
}

#[test]
fn with_target_is_evaluated_once_on_block_entry() {
    // Reassigning the index variable inside the body must not retarget
    // the block — the object expression is evaluated once, on entry.
    let vm = run(
        "Sub MySub()\n    i = 1\n    With Cells(i, 1)\n        i = 5\n        .Value = 3\n    \
             End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(5, 1), Variant::Empty);
}

#[test]
fn bare_dot_member_resolves_inside_nested_block_constructs() {
    let vm = run(
        "Sub MySub()\n    With Range(\"A1\")\n        For i = 1 To 2\n            \
             If i = 2 Then\n                .Value = 4\n            End If\n        Next i\n    \
             End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
}

#[test]
fn with_object_variable_target_resolves_against_its_reference() {
    let vm = run(
        "Sub MySub()\n    Dim rng As Range\n    Set rng = Range(\"C3\")\n    With rng\n        \
             .Value = 5\n    End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(5));
}

#[test]
fn with_worksheet_variable_target_qualifies_cells_to_that_sheet() {
    let vm = run(
        "Sub MySub()\n    Sheets(\"Data\").Range(\"A1\").Value = 0\n    \
             Set ws = ActiveSheet\n    Sheets(\"Data\").Select\n    With ws\n        \
             .Cells(1, 1).Value = 42\n    End With\nEnd Sub\n",
    );
    // `ws` captured Sheet1 (the active sheet at Set time), so the write
    // lands there regardless of anything else.
    assert_eq!(
        vm.get_sheet_cells("sheet1")
            .and_then(|s| s.get(&(1, 1)))
            .map(|c| c.value.clone()),
        Some(Variant::Integer(42))
    );
}

#[test]
fn range_relative_cells_range_and_default_members_share_one_based_coordinates() {
    let vm = run(concat!(
        "Sub MySub()\n",
        "    Range(\"A1\") = 7\n",
        "    Cells(1, 2) = 8\n",
        "    Set base = Range(\"B2:D4\")\n",
        "    base.Range(\"A1:B1\").Value = 5\n",
        "    base.Cells(2, 2).Value = 22\n",
        "    base(3, 1) = 31\n",
        "    With base\n",
        "        .Cells(1, 3).Value = 13\n",
        "        .Range(\"B3\").Value = 33\n",
        "    End With\n",
        "    Set nested = base.Range(\"C3\")\n",
        "    nested.Value = 44\n",
        "    Set defaultItem = base(2, 2)\n",
        "    Set explicitItem = base.Item(3, 1)\n",
        "    literalDefault = Range(\"A1\")\n",
        "    sheetDefault = ActiveSheet.Cells(1, 2)\n",
        "    cellDefault = base(2, 2)\n",
        "    firstDefault = base(1)\n",
        "    rangeRead = base.Range(\"B3\").Value\n",
        "    objectRead = defaultItem.Value\n",
        "    explicitItemRead = explicitItem.Value\n",
        "    explicitScalarRead = base.Item(3, 1)\n",
        "    isArrayResult = IsArray(base)\n",
        "End Sub\n",
    ));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(8));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(5));
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(5));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(13));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(22));
    assert_eq!(vm.get_cell(4, 2), Variant::Integer(31));
    assert_eq!(vm.get_cell(4, 3), Variant::Integer(33));
    assert_eq!(vm.get_cell(4, 4), Variant::Integer(44));
    assert_eq!(vm.variables["literaldefault"], Variant::Integer(7));
    assert_eq!(vm.variables["sheetdefault"], Variant::Integer(8));
    assert_eq!(vm.variables["celldefault"], Variant::Integer(22));
    assert_eq!(vm.variables["firstdefault"], Variant::Integer(5));
    assert_eq!(vm.variables["rangeread"], Variant::Integer(33));
    assert_eq!(vm.variables["objectread"], Variant::Integer(22));
    assert_eq!(vm.variables["explicititemread"], Variant::Integer(31));
    assert_eq!(vm.variables["explicitscalarread"], Variant::Integer(31));
    assert_eq!(vm.variables["isarrayresult"], Variant::Boolean(true));
}

#[test]
fn worksheet_and_workbook_core_members_work_through_direct_and_object_references() {
    let program = parser::parse(concat!(
        "Sub MySub()\n",
        "    Worksheets(\"Data\").Range(\"B2\") = 41\n",
        "    directName = Worksheets(\"Data\").Name\n",
        "    directIndex = Worksheets(\"Data\").Index\n",
        "    directCount = Worksheets.Count\n",
        "    qualifiedCount = ThisWorkbook.Worksheets.Count\n",
        "    workbookName = ThisWorkbook.Name\n",
        "    Set book = ThisWorkbook\n",
        "    objectBookName = book.Name\n",
        "    objectCount = book.Sheets.Count\n",
        "    Set viaBook = book.Worksheets(\"Data\")\n",
        "    viaBookName = viaBook.Name\n",
        "    Set ws = Worksheets(\"Data\")\n",
        "    Set used = ws.UsedRange\n",
        "    usedValue = used.Value\n",
        "    visibleBefore = ws.Visible\n",
        "    ws.Activate\n",
        "    activeName = ActiveSheet.Name\n",
        "    Set dynamicUsed = ActiveSheet.UsedRange\n",
        "    dynamicUsedValue = dynamicUsed.Value\n",
        "    Set active = ThisWorkbook.ActiveSheet\n",
        "    activeIndex = active.Index\n",
        "    Worksheets(\"Sheet1\").Activate\n",
        "    ws.Visible = xlSheetVeryHidden\n",
        "    hiddenValue = ws.Visible\n",
        "    ws.Visible = xlSheetVisible\n",
        "    With ws\n",
        "        withName = .Name\n",
        "        .Visible = xlSheetHidden\n",
        "        withHiddenValue = .Visible\n",
        "        .Visible = xlSheetVisible\n",
        "    End With\n",
        "    Call ws.Activate()\n",
        "    ws.Name = \"Renamed\"\n",
        "    renamedName = ActiveSheet.Name\n",
        "    referenceName = ws.Name\n",
        "    activeReferenceName = active.Name\n",
        "    usedAfterRename = used.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    vm.xl.loaded_workbook_name = Some("Book.xlsm".to_string());
    vm.run_sub(&program, "MySub").unwrap();

    assert_eq!(vm.variables["directname"], Variant::Str("Data".into()));
    assert_eq!(vm.variables["directindex"], Variant::Integer(2));
    assert_eq!(vm.variables["directcount"], Variant::Integer(2));
    assert_eq!(vm.variables["qualifiedcount"], Variant::Integer(2));
    assert_eq!(
        vm.variables["workbookname"],
        Variant::Str("Book.xlsm".into())
    );
    assert_eq!(vm.variables["objectbookname"], vm.variables["workbookname"]);
    assert_eq!(vm.variables["objectcount"], Variant::Integer(2));
    assert_eq!(vm.variables["viabookname"], Variant::Str("Data".into()));
    assert_eq!(vm.variables["usedvalue"], Variant::Integer(41));
    assert_eq!(vm.variables["visiblebefore"], Variant::Integer(-1));
    assert_eq!(vm.variables["activename"], Variant::Str("Data".into()));
    assert_eq!(vm.variables["dynamicusedvalue"], Variant::Integer(41));
    assert_eq!(vm.variables["activeindex"], Variant::Integer(2));
    assert_eq!(vm.variables["hiddenvalue"], Variant::Integer(2));
    assert_eq!(vm.variables["withname"], Variant::Str("Data".into()));
    assert_eq!(vm.variables["withhiddenvalue"], Variant::Integer(0));
    assert_eq!(vm.variables["renamedname"], Variant::Str("Renamed".into()));
    assert_eq!(vm.variables["referencename"], vm.variables["renamedname"]);
    assert_eq!(
        vm.variables["activereferencename"],
        vm.variables["renamedname"]
    );
    assert_eq!(vm.variables["usedafterrename"], Variant::Integer(41));
}

#[test]
fn worksheet_visibility_rejects_hiding_active_or_last_visible_sheet() {
    let active =
        parser::parse("Sub Main()\n    ActiveSheet.Visible = xlSheetHidden\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    assert_eq!(
        vm.run_sub(&active, "Main").unwrap_err(),
        "Cannot hide the active worksheet"
    );

    let last = parser::parse(concat!(
        "Sub Main()\n",
        "    Worksheets(\"Data\").Activate\n",
        "    Worksheets(\"Sheet1\").Visible = xlSheetHidden\n",
        "    Worksheets(\"Data\").Visible = xlSheetHidden\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    assert_eq!(
        vm.run_sub(&last, "Main").unwrap_err(),
        "Workbook must contain at least one visible worksheet"
    );
}

#[test]
fn three_levels_of_nested_with_restore_each_outer_target() {
    let vm = run(
        "Sub MySub()\n    With Range(\"A1\")\n        .Value = 1\n        \
             With Range(\"B1\")\n            .Value = 2\n            With Range(\"C1\")\n                \
             .Value = 3\n            End With\n            .Value = .Value + 20\n        End With\n        \
             .Value = .Value + 10\n    End With\nEnd Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(11));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(22));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(3));
}

#[test]
fn the_with_stack_is_empty_again_after_a_block_completes() {
    let vm =
        run("Sub MySub()\n    With Range(\"A1\")\n        .Value = 1\n    End With\nEnd Sub\n");
    assert!(vm.vba.with_stack.is_empty());
}

#[test]
fn the_with_stack_does_not_leak_after_an_exit_sub_inside_a_with_body() {
    // The pop must happen on the early-exit path too — a leaked entry
    // would silently mis-resolve whatever `.member` ran next.
    let vm = run(
        "Sub MySub()\n    With Range(\"A1\")\n        .Value = 1\n        Exit Sub\n    \
             End With\nEnd Sub\n",
    );
    assert!(vm.vba.with_stack.is_empty());
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

#[test]
fn the_with_stack_does_not_leak_after_a_runtime_error_inside_a_with_body() {
    let prog = parser::parse(
        "Sub MySub()\n    With Range(\"A1\")\n        .Value = 1 / 0\n    End With\nEnd Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    assert!(vm.run_sub(&prog, "mysub").is_err());
    assert!(vm.vba.with_stack.is_empty());
}

#[test]
fn a_bare_dot_member_with_no_enclosing_with_block_is_a_runtime_error() {
    // It used to be a *parse* error; a bare `.member` is now a general
    // statement form, so the "no target" case moves to runtime rather
    // than disappearing.
    assert_eq!(
        run_err("Sub MySub()\n    .Value = 1\nEnd Sub\n"),
        OBJECT_NOT_SET
    );
}

#[test]
fn a_with_block_over_an_unset_object_variable_raises_error_91() {
    assert_eq!(
        run_err(
            "Sub MySub()\n    Dim r As Range\n    With r\n        .Value = 1\n    End With\nEnd Sub\n"
        ),
        OBJECT_NOT_SET
    );
}

// ── Variant::Null — VBA's "no valid data" value ─────────────────────────
// Every expectation below is the documented rule from Microsoft's own VBA
// language reference (the +, -, &, comparison, And/Or/Xor/Not operator
// pages and the If...Then...Else statement page), not elixcee's prior
// behavior — which folded Null into Empty and so got all of them wrong.

#[test]
fn null_is_distinct_from_empty() {
    let vm = run(
        "Sub MySub()\n    Dim e\n    n = Null\n    a = IsNull(n)\n    b = IsEmpty(n)\n    \
             c = IsNull(e)\n    d = IsEmpty(e)\n    t = TypeName(n)\n    v = VarType(n)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Boolean(true));
    assert_eq!(vm.variables["b"], Variant::Boolean(false));
    assert_eq!(vm.variables["c"], Variant::Boolean(false));
    assert_eq!(vm.variables["d"], Variant::Boolean(true));
    assert_eq!(vm.variables["t"], Variant::Str("Null".into()));
    assert_eq!(vm.variables["v"], Variant::Integer(1)); // vbNull
}

#[test]
fn isobject_distinguishes_object_nothing_from_empty_and_scalars() {
    let vm = run(
        "Sub MySub()\n    Dim r As Range\n    Dim emptyValue\n    r1 = IsObject(r)\n    r2 = IsObject(emptyValue)\n    n = Null\n    r3 = IsObject(n)\n    x = 1\n    r4 = IsObject(x)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["r1"], Variant::Boolean(true));
    assert_eq!(vm.variables["r2"], Variant::Boolean(false));
    assert_eq!(vm.variables["r3"], Variant::Boolean(false));
    assert_eq!(vm.variables["r4"], Variant::Boolean(false));
}

#[test]
fn arithmetic_propagates_null_from_either_side() {
    let vm = run(
        "Sub MySub()\n    n = Null\n    a = n + 5\n    b = 5 + n\n    c = n - 1\n    \
             d = n * 3\n    e = 2 + 3\nEnd Sub\n",
    );
    for k in ["a", "b", "c", "d"] {
        assert_eq!(vm.variables[k], Variant::Null, "{} should be Null", k);
    }
    // Ordinary arithmetic is untouched.
    assert_eq!(vm.variables["e"], Variant::Integer(5));
}

#[test]
fn concat_propagates_null_only_when_both_sides_are_null() {
    let vm = run(
        "Sub MySub()\n    n = Null\n    a = n & \"x\"\n    b = \"x\" & n\n    \
             c = n & n\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Str("x".into()));
    assert_eq!(vm.variables["b"], Variant::Str("x".into()));
    assert_eq!(vm.variables["c"], Variant::Null);
}

#[test]
fn every_comparison_operator_propagates_null() {
    let vm = run(
        "Sub MySub()\n    n = Null\n    a = (5 < n)\n    b = (5 <= n)\n    c = (5 > n)\n    \
             d = (5 >= n)\n    e = (5 = n)\n    f = (5 <> n)\n    g = (n = n)\n    \
             h = (3 < 5)\nEnd Sub\n",
    );
    for k in ["a", "b", "c", "d", "e", "f", "g"] {
        assert_eq!(vm.variables[k], Variant::Null, "{} should be Null", k);
    }
    // Ordinary comparison is untouched.
    assert_eq!(vm.variables["h"], Variant::Boolean(true));
}

#[test]
fn logical_operators_follow_the_documented_three_valued_tables() {
    // The two rows where Null does NOT propagate — the answer is already
    // determined without the missing operand.
    let vm = run(
        "Sub MySub()\n    n = Null\n    a = (False And n)\n    b = (True And n)\n    \
             c = (True Or n)\n    d = (False Or n)\n    e = (True Xor n)\n    \
             f = (Not n)\nEnd Sub\n",
    );
    assert_eq!(vm.variables["a"], Variant::Boolean(false));
    assert_eq!(vm.variables["b"], Variant::Null);
    assert_eq!(vm.variables["c"], Variant::Boolean(true));
    assert_eq!(vm.variables["d"], Variant::Null);
    assert_eq!(vm.variables["e"], Variant::Null);
    assert_eq!(vm.variables["f"], Variant::Null);
}

#[test]
fn a_null_condition_is_treated_as_false_not_an_error() {
    // Documented on the If...Then...Else page: "If condition is Null,
    // condition is treated as False."
    let vm = run(
        "Sub MySub()\n    n = Null\n    taken = 0\n    If n Then\n        taken = 1\n    \
             Else\n        taken = 2\n    End If\nEnd Sub\n",
    );
    assert_eq!(vm.variables["taken"], Variant::Integer(2));
}

#[test]
fn a_null_reaching_a_genuinely_numeric_context_raises_error_94() {
    assert_eq!(
        run_err("Sub MySub()\n    n = Null\n    x = CLng(n)\nEnd Sub\n"),
        "Invalid use of Null"
    );
}

#[test]
fn a_non_numeric_string_operand_of_an_arithmetic_operator_is_a_type_mismatch() {
    // Documented on the + operator page: "One expression is a numeric
    // data type and the other is a String | A `Type mismatch` error
    // occurs." Scoped to the arithmetic operators — `to_f64`'s own
    // message, and its ~53 other call sites, are unchanged.
    assert_eq!(
        run_err(
            "Sub MySub()\n    Dim v1, v2\n    v1 = \"abc\"\n    v2 = 3\n    x = v1 + v2\nEnd Sub\n"
        ),
        "Type mismatch"
    );
}

#[test]
fn a_numeric_looking_string_still_adds_rather_than_type_mismatching() {
    // The complement of the test above: `arith_to_f64` must only fire on
    // a string that genuinely can't convert.
    let vm =
        run("Sub MySub()\n    Dim v1, v2\n    v1 = \"34\"\n    v2 = 6\n    x = v1 + v2\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(40));
}

#[test]
fn for_each_binds_the_loop_variable_as_a_live_single_cell_range() {
    let vm = run(
        "Sub MySub()\n    Range(\"A1\").Value = 4\n    Range(\"A2\").Value = 6\n    \
             Dim c As Range\n    t = 0\n    For Each c In Range(\"A1:A2\")\n        \
             t = t + c.Value\n    Next c\nEnd Sub\n",
    );
    assert_eq!(vm.variables["t"], Variant::Integer(10));
}

// ── run_sub's pre-flight compile-check (check::compile_check_errors) ────
// Real VBA compiles the whole module before running any of it, and never
// lets `On Error` trap a compile error — these confirm `run_sub` gets
// both properties by running the check before `call_sub_def`.

#[test]
fn a_compile_error_prevents_even_the_entrypoints_own_earlier_statements_from_running() {
    let mut vm = Vm::new();
    let prog = parser::parse("Sub MySub()\n    x = 1\n    GoTo Nowhere\nEnd Sub\n").unwrap();
    vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(!vm.variables.contains_key("x"));
}

#[test]
fn a_compile_error_in_an_unrelated_sub_still_blocks_the_entrypoint_from_running() {
    // Whole-module semantics: Innocent itself has no problem, but
    // Broken's undefined label is enough to fail the whole run.
    let mut vm = Vm::new();
    let prog = parser::parse(concat!(
        "Sub Broken()\n",
        "    GoTo Nowhere\n",
        "End Sub\n",
        "Sub Innocent()\n",
        "    x = 42\n",
        "End Sub\n",
    ))
    .unwrap();
    let err = vm.run_sub(&prog, "innocent").unwrap_err();
    assert_eq!(err, "GoTo: label 'nowhere' not found");
    assert!(!vm.variables.contains_key("x"));
}

#[test]
fn on_error_resume_next_does_not_catch_a_compile_error() {
    let mut vm = Vm::new();
    let prog = parser::parse(concat!(
        "Sub MySub()\n",
        "    On Error Resume Next\n",
        "    x = 1\n",
        "    GoTo Nowhere\n",
        "    y = 2\n",
        "End Sub\n",
    ))
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "GoTo: label 'nowhere' not found");
    // Not just uncaught — never ran at all (the whole point of a
    // pre-flight check), unlike a genuine runtime error under Resume
    // Next, which would leave x set and skip only the failing line.
    assert!(!vm.variables.contains_key("x"));
}

#[test]
fn on_error_goto_does_not_catch_an_undefined_procedure_call() {
    let mut vm = Vm::new();
    let prog = parser::parse(concat!(
        "Sub MySub()\n",
        "    On Error GoTo Handler\n",
        "    Call DoesNotExist()\n",
        "    Exit Sub\n",
        "Handler:\n",
        "    n = Err.Number\n",
        "End Sub\n",
    ))
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "Sub/Function 'doesnotexist' not found");
    assert!(!vm.variables.contains_key("n"));
}

#[test]
fn an_argument_count_mismatch_is_caught_before_the_call_runs() {
    let mut vm = Vm::new();
    let prog = parser::parse(concat!(
        "Sub Helper(a, b)\n",
        "    x = a + b\n",
        "End Sub\n",
        "Sub MySub()\n",
        "    Call Helper(1)\n",
        "End Sub\n",
    ))
    .unwrap();
    let err = vm.run_sub(&prog, "mysub").unwrap_err();
    assert_eq!(err, "'helper' expects 2 argument(s), got 1");
}

#[test]
fn a_clean_program_runs_normally_through_the_new_pre_flight_check() {
    let vm = run("Sub MySub()\n    x = 1 + 2\nEnd Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(3));
}

#[test]
fn run_sub_multi_pre_flight_check_covers_every_module_not_just_the_entrypoints() {
    // Entrypoint is Innocent (module2), but module1's Broken has the
    // compile error — must still block the whole run, same as the
    // single-module case, since real VBA compiles the whole project.
    let modules = vec![
        module("module1", "Sub Broken()\n    GoTo Nowhere\nEnd Sub\n"),
        module("module2", "Sub Innocent()\n    x = 42\nEnd Sub\n"),
    ];
    let mut vm = Vm::new();
    let err = vm.run_sub_multi(&modules, "Innocent").unwrap_err();
    assert_eq!(err, "GoTo: label 'nowhere' not found");
    assert!(!vm.variables.contains_key("x"));
}

#[test]
fn run_sub_multi_pre_flight_check_does_not_misflag_a_legitimate_cross_module_call() {
    // Regression guard for the exact risk this design has to avoid:
    // compile_check_errors only ever sees one module's own Program, so
    // run_sub_multi must build other_module_names per module (mirroring
    // main.rs's own multi-module `elixcee check` path) or this would
    // wrongly reject Main's call to Helper as undefined.
    let modules = vec![
        module(
            "module1",
            "Sub Helper()\n    Cells(1, 1).Value = 1\nEnd Sub\n",
        ),
        module(
            "module2",
            "Sub Main()\n    Call Helper()\n    x = 42\nEnd Sub\n",
        ),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["x"], Variant::Integer(42));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

// ── R1: bulk worksheet range/row API core (resolve_sheet_key,
// sheet_used_range, next_append_row, read_rect, write_rect,
// iter_rows_values) ─────────────────────────────────────────────────────

#[test]
fn resolve_sheet_key_none_returns_the_active_sheet() {
    let vm = Vm::new();
    assert_eq!(vm.resolve_sheet_key(None).unwrap(), "sheet1");
}

#[test]
fn resolve_sheet_key_looks_up_case_insensitively() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet2");
    assert_eq!(vm.resolve_sheet_key(Some("SHEET2")).unwrap(), "sheet2");
    assert_eq!(vm.resolve_sheet_key(Some("sheet2")).unwrap(), "sheet2");
    assert_eq!(vm.resolve_sheet_key(Some("Sheet2")).unwrap(), "sheet2");
}

#[test]
fn resolve_sheet_key_errors_on_an_unknown_name() {
    let vm = Vm::new();
    let err = vm.resolve_sheet_key(Some("Typo")).unwrap_err();
    assert!(err.contains("Typo"), "{err:?}");
}

#[test]
fn sheet_used_range_is_none_on_an_empty_sheet() {
    let vm = Vm::new();
    assert_eq!(vm.sheet_used_range("sheet1"), None);
}

#[test]
fn sheet_used_range_a_single_cell_is_both_corners() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (3, 3),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    assert_eq!(vm.sheet_used_range("sheet1"), Some(((3, 3), (3, 3))));
}

#[test]
fn sheet_used_range_is_the_true_bounding_box_not_anchored_at_1_1() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (3, 3),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    vm.cells_mut().insert(
        (7, 5),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    assert_eq!(vm.sheet_used_range("sheet1"), Some(((3, 3), (7, 5))));
}

#[test]
fn sheet_used_range_handles_a_sparse_sheet() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    vm.cells_mut().insert(
        (50, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    assert_eq!(vm.sheet_used_range("sheet1"), Some(((1, 1), (50, 1))));
}

#[test]
fn sheet_used_range_counts_null_but_not_empty() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (10, 1),
        CellContent {
            formula: None,
            value: Variant::Null,
        },
    );
    vm.cells_mut().insert(
        (99, 1),
        CellContent {
            formula: None,
            value: Variant::Empty,
        },
    );
    assert_eq!(vm.sheet_used_range("sheet1"), Some(((10, 1), (10, 1))));
    assert_eq!(vm.read_rect("sheet1", 10, 1, 10, 1)[0][0], Variant::Null);
}

#[test]
fn next_append_row_is_1_on_an_empty_sheet() {
    let mut vm = Vm::new();
    assert_eq!(vm.next_append_row("sheet1"), 1);
}

#[test]
fn next_append_row_uses_the_real_max_on_a_sparse_sheet() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (50, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    assert_eq!(vm.next_append_row("sheet1"), 51);
}

#[test]
fn append_row_values_advances_without_rescanning_semantics() {
    let mut vm = Vm::new();
    assert_eq!(vm.append_row_values("sheet1", vec![Variant::Integer(1)]), 1);
    assert_eq!(vm.append_row_values("sheet1", vec![Variant::Integer(2)]), 2);
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(2));
}

#[test]
fn append_row_values_does_not_advance_for_an_all_empty_row() {
    let mut vm = Vm::new();
    assert_eq!(vm.append_row_values("sheet1", vec![Variant::Empty]), 1);
    assert_eq!(vm.append_row_values("sheet1", vec![Variant::Empty]), 1);
}

#[test]
fn general_cell_mutation_invalidates_the_append_row_cache() {
    let mut vm = Vm::new();
    assert_eq!(vm.append_row_values("sheet1", vec![Variant::Integer(1)]), 1);
    vm.cells_mut().insert(
        (50, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(50),
        },
    );
    assert_eq!(
        vm.append_row_values("sheet1", vec![Variant::Integer(51)]),
        51
    );
}

#[test]
fn read_rect_returns_empty_for_gaps() {
    let vm = Vm::new();
    let grid = vm.read_rect("sheet1", 1, 1, 2, 2);
    assert_eq!(
        grid,
        vec![
            vec![Variant::Empty, Variant::Empty],
            vec![Variant::Empty, Variant::Empty],
        ]
    );
}

#[test]
fn read_rect_preserves_every_variant_kind() {
    let mut vm = Vm::new();
    let values = [
        (1, 1, Variant::Integer(42)),
        (1, 2, Variant::Float(1.5)),
        (1, 3, Variant::Str("hi".into())),
        (1, 4, Variant::Boolean(true)),
        (1, 5, Variant::Date(45366)),
        (1, 6, Variant::Error(ExcelError::DivZero)),
    ];
    for &(r, c, ref v) in &values {
        vm.cells_mut().insert(
            (r, c),
            CellContent {
                formula: None,
                value: v.clone(),
            },
        );
    }
    let grid = vm.read_rect("sheet1", 1, 1, 1, 6);
    for (i, (_, _, v)) in values.iter().enumerate() {
        assert_eq!(&grid[0][i], v);
    }
}

#[test]
fn read_rect_on_a_formula_cell_returns_its_evaluated_value() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: Some("=1+2".to_string()),
            value: Variant::Integer(3),
        },
    );
    assert_eq!(
        vm.read_rect("sheet1", 1, 1, 1, 1)[0][0],
        Variant::Integer(3)
    );
}

#[test]
fn read_rect_large_dense_cache_is_invalidated_by_write_rect() {
    let mut vm = Vm::new();
    let values: Vec<Vec<Variant>> = (1..=32)
        .map(|row| {
            (1..=32)
                .map(|col| Variant::Integer((row * 100 + col) as i64))
                .collect()
        })
        .collect();
    vm.write_rect("sheet1", (1, 1), &values);
    assert_eq!(
        vm.read_rect("sheet1", 1, 1, 32, 32)[31][31],
        Variant::Integer(3232)
    );
    vm.write_rect("sheet1", (32, 32), &[vec![Variant::Str("updated".into())]]);
    assert_eq!(
        vm.read_rect("sheet1", 1, 1, 32, 32)[31][31],
        Variant::Str("updated".into())
    );
}

#[test]
fn write_rect_incrementally_updates_cached_sparse_tile() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    assert_eq!(
        vm.read_rect("sheet1", 1, 1, 32, 32)[0][0],
        Variant::Integer(1)
    );
    vm.write_rect("sheet1", (2, 2), &[vec![Variant::Integer(2)]]);
    assert_eq!(
        vm.read_rect("sheet1", 1, 1, 32, 32)[1][1],
        Variant::Integer(2)
    );
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Empty]]);
    assert_eq!(vm.read_rect("sheet1", 1, 1, 32, 32)[0][0], Variant::Empty);
}

#[test]
fn write_rect_invalidates_only_affected_tiles_for_large_writes() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &vec![vec![Variant::Integer(1); 64]; 64]);
    let _ = vm.read_rect("sheet1", 1, 1, 64, 64);
    vm.write_rect("sheet1", (65, 65), &[vec![Variant::Integer(9)]]);
    let _ = vm.read_rect("sheet1", 65, 65, 96, 96);
    vm.write_rect("sheet1", (1, 1), &vec![vec![Variant::Integer(7); 64]; 64]);
    let rect = vm.read_rect("sheet1", 1, 1, 64, 64);
    assert_eq!(rect[0][0], Variant::Integer(7));
    assert_eq!(rect[63][63], Variant::Integer(7));
    assert_eq!(
        vm.read_rect("sheet1", 65, 65, 65, 65)[0][0],
        Variant::Integer(9)
    );
}

#[test]
fn read_rect_large_sparse_cache_preserves_empty_gaps() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (2, 30),
        &[vec![
            Variant::Integer(7),
            Variant::Empty,
            Variant::Boolean(true),
        ]],
    );
    let rect = vm.read_rect("sheet1", 1, 1, 64, 64);
    assert_eq!(rect[1][29], Variant::Integer(7));
    assert_eq!(rect[1][30], Variant::Empty);
    assert_eq!(rect[1][31], Variant::Boolean(true));
    assert_eq!(rect[63][63], Variant::Empty);
}

#[test]
fn read_rect_sparse_cache_keeps_empty_tiles_without_value_arrays() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (2, 2), &[vec![Variant::Integer(7)]]);
    let _ = vm.read_rect("sheet1", 1, 1, 64, 64);
    let cache = vm
        .xl
        .cell_tile_cache
        .lock()
        .expect("cell tile cache mutex poisoned");
    let tiles = cache.get("sheet1").expect("sheet cache populated");
    assert_eq!(tiles.len(), 4);
    assert_eq!(tiles.values().filter(|(tile, _)| tile.is_none()).count(), 3);
    assert_eq!(tiles.values().filter(|(tile, _)| tile.is_some()).count(), 1);
}

#[test]
fn read_rect_cache_tracks_sheet_rename() {
    let mut vm = Vm::new();
    let values = vec![vec![Variant::Integer(9); 32]; 32];
    vm.write_rect("sheet1", (1, 1), &values);
    assert_eq!(
        vm.read_rect("sheet1", 1, 1, 32, 32)[0][0],
        Variant::Integer(9)
    );
    vm.rename_sheet("sheet1", "Renamed").unwrap();
    assert_eq!(
        vm.read_rect("RENAMED", 1, 1, 32, 32)[31][31],
        Variant::Integer(9)
    );
}

#[test]
fn read_rect_beyond_tile_cache_limit_uses_uncached_path() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    let rect = vm.read_rect("sheet1", 1, 1, 544, 544);
    assert_eq!(rect[0][0], Variant::Integer(1));
    let cache = vm
        .xl
        .cell_tile_cache
        .lock()
        .expect("cell tile cache mutex poisoned");
    assert!(cache.get("sheet1").is_none_or(HashMap::is_empty));
}

#[test]
fn read_rect_tile_cache_evicts_the_least_recently_used_tile() {
    let vm = Vm::new();
    for tile_col in 0..256 {
        let col = tile_col * CELL_TILE_SIZE + 1;
        let _ = vm.read_rect("sheet1", 1, col, CELL_TILE_SIZE, col + CELL_TILE_SIZE - 1);
    }
    let _ = vm.read_rect("sheet1", 1, 1, CELL_TILE_SIZE, CELL_TILE_SIZE);
    let _ = vm.read_rect(
        "sheet1",
        1,
        257 * CELL_TILE_SIZE + 1,
        CELL_TILE_SIZE,
        258 * CELL_TILE_SIZE,
    );
    let cache = vm
        .xl
        .cell_tile_cache
        .lock()
        .expect("cell tile cache mutex poisoned");
    let tiles = cache.get("sheet1").expect("sheet cache populated");
    assert_eq!(tiles.len(), 256);
    assert!(tiles.contains_key(&(0, 0)));
    assert!(!tiles.contains_key(&(0, 1)));
}

#[test]
fn write_rect_writes_the_exact_grid_at_the_exact_offset() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (2, 3),
        &[
            vec![Variant::Integer(1), Variant::Integer(2)],
            vec![Variant::Integer(3), Variant::Integer(4)],
        ],
    );
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(1));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(2));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(3));
    assert_eq!(vm.get_cell(3, 4), Variant::Integer(4));
}

#[test]
fn write_rect_on_a_non_active_sheet_does_not_change_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet2");
    vm.write_rect("sheet2", (1, 1), &[vec![Variant::Integer(9)]]);
    assert_eq!(vm.active_sheet, "sheet1");
    let written = vm.get_sheet_cells("sheet2").unwrap().get(&(1, 1)).unwrap();
    assert_eq!(written.value, Variant::Integer(9));
    assert_eq!(written.formula, None);
}

#[test]
fn write_rect_into_a_non_anchor_merged_cell_does_not_error() {
    // B1:D1 merged; writing at C1 (a covered, non-anchor cell) must
    // succeed and store the value -- matches real Excel's own plain
    // `.Value=` behavior and PyVm::set_cell's existing lack of any merge
    // check, per docs/openpyxl-gap-audit.md's design note.
    let mut vm = vm_with_merge("sheet1", ((1, 2), (1, 4)));
    vm.write_rect("sheet1", (1, 3), &[vec![Variant::Integer(5)]]);
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(5));
}

#[test]
fn write_rect_into_a_protected_sheet_does_not_error() {
    // No VBA construct reachable from here that both protects a sheet
    // AND leaves it selectable for a raw write_rect call, so this
    // injects `protected_sheets` directly, the same way merge/hidden-row
    // tests inject state with no VBA syntax to create it.
    let mut vm = Vm::new();
    vm.xl.protected_sheets.insert("sheet1".to_string());
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Integer(1)]]);
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
}

#[test]
fn end_xlup_sees_a_bulk_write() {
    // `last_nonempty_row` is VBA's `End(xlUp)`: a bulk write followed by it
    // in the same `Vm` must not see stale data.
    let mut vm = Vm::new();
    assert_eq!(vm.last_nonempty_row(1, 100), 1);
    vm.write_rect("sheet1", (10, 1), &[vec![Variant::Integer(42)]]);
    assert_eq!(vm.last_nonempty_row(1, 100), 10);
}

#[test]
fn iter_rows_values_on_an_empty_sheet_with_no_explicit_max_row_is_empty() {
    let vm = Vm::new();
    assert_eq!(
        vm.iter_rows_values("sheet1", 1, None, 1, None),
        Vec::<Vec<Variant>>::new()
    );
}

#[test]
fn iter_rows_values_on_an_empty_sheet_with_an_explicit_max_row_returns_empties() {
    let vm = Vm::new();
    let grid = vm.iter_rows_values("sheet1", 1, Some(3), 1, None);
    assert_eq!(grid.len(), 3);
    assert!(grid.iter().all(|row| row == &[Variant::Empty]));
}

#[test]
fn iter_rows_values_short_circuit_keys_on_max_row_not_max_col() {
    // max_col given explicitly but max_row is not -- still [] on an
    // empty sheet, proving the short-circuit is about max_row.
    let vm = Vm::new();
    assert_eq!(
        vm.iter_rows_values("sheet1", 1, None, 1, Some(3)),
        Vec::<Vec<Variant>>::new()
    );
}

#[test]
fn iter_rows_values_defaults_to_the_used_range() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    let grid = vm.iter_rows_values("sheet1", 1, None, 1, None);
    assert_eq!(
        grid,
        vec![
            vec![Variant::Empty, Variant::Empty],
            vec![Variant::Empty, Variant::Integer(1)]
        ]
    );
}

#[test]
fn iter_rows_values_on_a_reversed_numeric_window_is_empty_not_a_panic() {
    let vm = Vm::new();
    assert_eq!(
        vm.iter_rows_values("sheet1", 5, Some(2), 1, None),
        Vec::<Vec<Variant>>::new()
    );
}

#[test]
fn iter_cols_values_on_an_empty_sheet_with_no_explicit_max_col_is_empty() {
    let vm = Vm::new();
    assert_eq!(
        vm.iter_cols_values("sheet1", 1, None, 1, None),
        Vec::<Vec<Variant>>::new()
    );
}

#[test]
fn iter_cols_values_on_an_empty_sheet_with_an_explicit_max_col_returns_empties() {
    let vm = Vm::new();
    let grid = vm.iter_cols_values("sheet1", 1, None, 1, Some(3));
    assert_eq!(grid.len(), 3);
    assert!(grid.iter().all(|col| col == &[Variant::Empty]));
}

#[test]
fn iter_cols_values_short_circuit_keys_on_max_col_not_max_row() {
    // max_row given explicitly but max_col is not -- still [] on an
    // empty sheet, proving the short-circuit is about max_col.
    let vm = Vm::new();
    assert_eq!(
        vm.iter_cols_values("sheet1", 1, Some(3), 1, None),
        Vec::<Vec<Variant>>::new()
    );
}

#[test]
fn iter_cols_values_defaults_to_the_used_range() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    let grid = vm.iter_cols_values("sheet1", 1, None, 1, None);
    assert_eq!(
        grid,
        vec![
            vec![Variant::Empty, Variant::Empty],
            vec![Variant::Empty, Variant::Integer(1)]
        ]
    );
}

#[test]
fn iter_cols_values_on_a_reversed_numeric_window_is_empty_not_a_panic() {
    let vm = Vm::new();
    assert_eq!(
        vm.iter_cols_values("sheet1", 1, None, 5, Some(2)),
        Vec::<Vec<Variant>>::new()
    );
}

#[test]
fn iter_cols_values_is_the_transpose_of_iter_rows_values_on_the_same_bounds() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    vm.cells_mut().insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    vm.cells_mut().insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(3),
        },
    );
    vm.cells_mut().insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Integer(4),
        },
    );
    let rows = vm.iter_rows_values("sheet1", 1, Some(2), 1, Some(2));
    let cols = vm.iter_cols_values("sheet1", 1, Some(2), 1, Some(2));
    let transposed_rows: Vec<Vec<Variant>> = (0..rows[0].len())
        .map(|ci| rows.iter().map(|row| row[ci].clone()).collect())
        .collect();
    assert_eq!(cols, transposed_rows);
}

// ── 0.16.0-A1: tables (read-only parse + structural-edit shift) ─────────

fn sample_table(ref_range: MergeRect) -> TableDef {
    TableDef {
        name: "Table1".to_string(),
        display_name: "Table1".to_string(),
        ref_range,
        header_row_count: 1,
        totals_row_count: 0,
        totals_row_shown: true,
        columns: vec![],
        style_name: None,
        auto_filter_ref: None,
        autofilter_columns: Vec::new(),
        source_part: String::new(),
        pending_edits: Vec::new(),
    }
}

#[test]
fn insert_rows_on_sheet_shifts_a_tables_ref_below_the_insertion_point() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((10, 1), (13, 3)))]);
    vm.insert_rows_on_sheet("sheet1", 5, 2).unwrap();
    assert_eq!(
        vm.xl.tables.get("sheet1").unwrap()[0].ref_range,
        ((12, 1), (15, 3))
    );
}

#[test]
fn insert_rows_on_sheet_shifts_a_tables_nested_auto_filter_ref_too() {
    // Regression: a real Excel table's nested <autoFilter> covers the same area as
    // the table's own ref -- shifting only ref_range and leaving auto_filter_ref
    // stale (found via the real-fixture verification script, fixture3) would report
    // a table whose reported filter range no longer matches its own reported range.
    let mut vm = Vm::new();
    let mut t = sample_table(((1, 1), (4, 3)));
    t.auto_filter_ref = Some(((1, 1), (4, 3)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    vm.insert_rows_on_sheet("sheet1", 1, 2).unwrap();
    let shifted = &vm.xl.tables.get("sheet1").unwrap()[0];
    assert_eq!(shifted.ref_range, ((3, 1), (6, 3)));
    assert_eq!(shifted.auto_filter_ref, Some(((3, 1), (6, 3))));
}

#[test]
fn insert_rows_on_sheet_records_a_persistable_edit_for_the_shifted_table() {
    // Regression: 0.16.0-A1's structural-edit shift updated in-memory `ref_range`/
    // `auto_filter_ref` (so `tables()` reported correctly) but never recorded
    // anything for the writer to persist -- the on-disk table1.xml stayed stale.
    // 0.16.0-A2 closes this by pushing the same TableEditOps a real `edit_table`
    // resize would.
    let mut vm = Vm::new();
    let mut t = sample_table(((1, 1), (4, 3)));
    t.auto_filter_ref = Some(((1, 1), (4, 3)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    vm.insert_rows_on_sheet("sheet1", 1, 2).unwrap();
    let edits = &vm.xl.tables.get("sheet1").unwrap()[0].pending_edits;
    assert!(
        edits
            .iter()
            .any(|e| matches!(e, TableEditOp::Resize(((3, 1), (6, 3)))))
    );
    assert!(
        edits
            .iter()
            .any(|e| matches!(e, TableEditOp::ResizeAutoFilter(((3, 1), (6, 3)))))
    );
}

#[test]
fn edit_table_on_sheet_renames_resizes_restyles_and_toggles_totals_row() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.edit_table_on_sheet(
        "sheet1",
        "Table1",
        Some("Renamed"),
        Some(((1, 1), (5, 3))),
        Some("TableStyleLight1"),
        Some(false),
        &[],
        &[],
    )
    .unwrap();
    let t = &vm.xl.tables.get("sheet1").unwrap()[0];
    assert_eq!(t.display_name, "Renamed");
    assert_eq!(t.ref_range, ((1, 1), (5, 3)));
    assert_eq!(t.style_name.as_deref(), Some("TableStyleLight1"));
    assert!(!t.totals_row_shown);
    // Every requested change is also recorded for the writer.
    assert_eq!(t.pending_edits.len(), 4);
}

#[test]
fn edit_table_on_sheet_rejects_an_unknown_table_name() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    let err = vm
        .edit_table_on_sheet("sheet1", "NoSuchTable", None, None, None, None, &[], &[])
        .unwrap_err();
    assert!(err.contains("NoSuchTable"));
}

#[test]
fn edit_table_on_sheet_add_column_appends_and_widens_ref() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.edit_table_on_sheet(
        "sheet1",
        "Table1",
        None,
        None,
        None,
        None,
        &["Total".to_string()],
        &[],
    )
    .unwrap();
    let t = &vm.xl.tables.get("sheet1").unwrap()[0];
    assert_eq!(t.ref_range, ((1, 1), (4, 4)));
    assert_eq!(t.columns.len(), 1);
    assert_eq!(t.columns[0].name, "Total");
    // Regression: AddColumn's own XML patch only touches <tableColumns> -- the
    // widened ref must ALSO be recorded via its own Resize op, or the persisted
    // file's <table ref="..."> attribute goes stale while the in-memory struct
    // (and thus `tables()`) reports the correct, wider value.
    assert!(
        t.pending_edits
            .iter()
            .any(|e| matches!(e, TableEditOp::Resize(((1, 1), (4, 4)))))
    );
}

#[test]
fn structured_formula_follows_a_table_column_after_column_removal() {
    let mut vm = Vm::new();
    vm.xl.tables.insert(
        "sheet1".to_string(),
        vec![table_with_columns(&["A", "B", "C"], ((1, 1), (3, 3)))],
    );
    {
        let cells = vm.sheet_cells_mut("sheet1").unwrap();
        cells.insert(
            (2, 3),
            CellContent {
                formula: None,
                value: Variant::Integer(7),
            },
        );
        cells.insert(
            (3, 3),
            CellContent {
                formula: None,
                value: Variant::Integer(8),
            },
        );
        cells.insert(
            (1, 5),
            CellContent {
                formula: Some("=SUM(Table1[C])".to_string()),
                value: Variant::Empty,
            },
        );
    }
    vm.xl.workbook_formula_structure_dirty = true;
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(15));
    vm.edit_table_on_sheet(
        "sheet1",
        "Table1",
        None,
        None,
        None,
        None,
        &[],
        &["B".to_string()],
    )
    .unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(15));
}

fn table_with_columns(names: &[&str], ref_range: MergeRect) -> TableDef {
    let mut t = sample_table(ref_range);
    t.columns = names
        .iter()
        .map(|n| TableColumn {
            id: None,
            name: n.to_string(),
            totals_row_function: None,
            totals_row_label: None,
            calculated_column_formula: None,
        })
        .collect();
    t
}

#[test]
fn edit_table_on_sheet_remove_column_deletes_cells_and_shifts_the_rest_left() {
    // 3-column table (A=col1..C=col3), header row 1 + one data row 2, removing the
    // MIDDLE column "B" -- the tricky case: column C's data must shift into B's old
    // slot, formula and all, not just its resolved value.
    let mut vm = Vm::new();
    vm.xl.tables.insert(
        "sheet1".to_string(),
        vec![table_with_columns(&["A", "B", "C"], ((1, 1), (2, 3)))],
    );
    {
        let cells = vm.sheet_cells_mut("sheet1").unwrap();
        cells.insert(
            (2, 2),
            CellContent {
                formula: None,
                value: Variant::Str("b-value".into()),
            },
        );
        cells.insert(
            (2, 3),
            CellContent {
                formula: Some("=1+1".to_string()),
                value: Variant::Integer(2),
            },
        );
    }
    vm.edit_table_on_sheet(
        "sheet1",
        "Table1",
        None,
        None,
        None,
        None,
        &[],
        &["B".to_string()],
    )
    .unwrap();
    let t = &vm.xl.tables.get("sheet1").unwrap()[0];
    assert_eq!(t.ref_range, ((1, 1), (2, 2)));
    assert_eq!(
        t.columns
            .iter()
            .map(|c| c.name.as_str())
            .collect::<Vec<_>>(),
        vec!["A", "C"]
    );
    // Same regression as the AddColumn case above: RemoveColumn's XML patch only
    // touches <tableColumns>, the narrowed ref needs its own Resize op.
    assert!(
        t.pending_edits
            .iter()
            .any(|e| matches!(e, TableEditOp::Resize(((1, 1), (2, 2)))))
    );
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    // C's original content (formula included) landed at column 2, B's old slot.
    let moved = cells.get(&(2, 2)).unwrap();
    assert_eq!(moved.formula.as_deref(), Some("=1+1"));
    assert_eq!(moved.value, Variant::Integer(2));
    // Column 3 (the vacated slot after the shift) is empty, not a stale duplicate.
    assert!(cells.get(&(2, 3)).is_none());
}

#[test]
fn edit_table_on_sheet_remove_column_leaves_a_legitimately_blank_cell_alone_mid_shift() {
    // Regression: an earlier draft shifted columns by "copy until the source cell is
    // empty," which would stop early on a genuinely blank cell inside the table's
    // own data instead of continuing to the table's real right edge.
    let mut vm = Vm::new();
    vm.xl.tables.insert(
        "sheet1".to_string(),
        vec![table_with_columns(&["A", "B", "C", "D"], ((1, 1), (2, 4)))],
    );
    {
        let cells = vm.sheet_cells_mut("sheet1").unwrap();
        // Column C (col 3) is left genuinely blank -- no cell inserted at all.
        cells.insert(
            (2, 4),
            CellContent {
                formula: None,
                value: Variant::Str("d-value".into()),
            },
        );
    }
    vm.edit_table_on_sheet(
        "sheet1",
        "Table1",
        None,
        None,
        None,
        None,
        &[],
        &["A".to_string()],
    )
    .unwrap();
    let cells = vm.get_sheet_cells("sheet1").unwrap();
    // D's value must still reach column 3 (its new slot) despite C being blank.
    assert_eq!(
        cells.get(&(2, 3)).unwrap().value,
        Variant::Str("d-value".into())
    );
    assert!(cells.get(&(2, 4)).is_none());
}

#[test]
fn edit_table_on_sheet_rejects_removing_an_unknown_column_without_touching_anything() {
    let mut vm = Vm::new();
    vm.xl.tables.insert(
        "sheet1".to_string(),
        vec![table_with_columns(&["A", "B"], ((1, 1), (2, 2)))],
    );
    let err = vm
        .edit_table_on_sheet(
            "sheet1",
            "Table1",
            Some("ShouldNotApply"),
            None,
            None,
            None,
            &[],
            &["NoSuchColumn".to_string()],
        )
        .unwrap_err();
    assert!(err.contains("NoSuchColumn"));
    // All-or-nothing: the rename in the same call must not have partially applied.
    assert_eq!(
        vm.xl.tables.get("sheet1").unwrap()[0].display_name,
        "Table1"
    );
}

#[test]
fn create_table_on_sheet_derives_columns_from_the_header_row_and_defaults_names() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Str("Name".into()), Variant::Str("Qty".into())],
            vec![Variant::Str("Widget".into()), Variant::Integer(5)],
        ],
    );
    vm.create_table_on_sheet("sheet1", ((1, 1), (2, 2)), Some("Table1"), None, None)
        .unwrap();
    let t = &vm.xl.tables.get("sheet1").unwrap()[0];
    assert_eq!(t.name, "Table1");
    // display_name defaults to name when only name is given.
    assert_eq!(t.display_name, "Table1");
    assert_eq!(t.ref_range, ((1, 1), (2, 2)));
    assert_eq!(
        t.columns
            .iter()
            .map(|c| c.name.as_str())
            .collect::<Vec<_>>(),
        vec!["Name", "Qty"]
    );
    assert_eq!(t.auto_filter_ref, Some(((1, 1), (2, 2))));
    assert!(t.source_part.is_empty());
    assert!(!t.totals_row_shown);
}

#[test]
fn create_table_on_sheet_defaults_name_from_display_name_when_only_display_name_given() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Str("Col".into())]]);
    vm.create_table_on_sheet("sheet1", ((1, 1), (1, 1)), None, Some("Shown"), None)
        .unwrap();
    let t = &vm.xl.tables.get("sheet1").unwrap()[0];
    assert_eq!(t.name, "Shown");
    assert_eq!(t.display_name, "Shown");
}

#[test]
fn create_table_on_sheet_rejects_when_neither_name_nor_display_name_is_given() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Str("Col".into())]]);
    let err = vm
        .create_table_on_sheet("sheet1", ((1, 1), (1, 1)), None, None, None)
        .unwrap_err();
    assert!(err.contains("name"));
    assert!(vm.xl.tables.get("sheet1").is_none_or(|t| t.is_empty()));
}

#[test]
fn create_table_on_sheet_rejects_a_blank_header_cell() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[vec![Variant::Str("Name".into()), Variant::Empty]],
    );
    let err = vm
        .create_table_on_sheet("sheet1", ((1, 1), (2, 2)), Some("T"), None, None)
        .unwrap_err();
    assert!(err.contains("blank"));
    assert!(vm.xl.tables.get("sheet1").is_none_or(|t| t.is_empty()));
}

#[test]
fn create_table_on_sheet_rejects_a_ref_overlapping_an_existing_table() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.write_rect("sheet1", (2, 5), &[vec![Variant::Str("X".into())]]);
    let err = vm
        .create_table_on_sheet("sheet1", ((2, 2), (2, 5)), Some("T2"), None, None)
        .unwrap_err();
    assert!(err.contains("overlap"));
    // The would-be-overlapping table must not have been added.
    assert_eq!(vm.xl.tables.get("sheet1").unwrap().len(), 1);
}

#[test]
fn create_table_on_sheet_allows_a_non_overlapping_second_table_on_the_same_sheet() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.write_rect("sheet1", (1, 5), &[vec![Variant::Str("X".into())]]);
    vm.create_table_on_sheet("sheet1", ((1, 5), (1, 5)), Some("T2"), None, None)
        .unwrap();
    assert_eq!(vm.xl.tables.get("sheet1").unwrap().len(), 2);
}

#[test]
fn insert_cols_on_sheet_shifts_a_tables_ref_on_the_column_axis_only() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 5), (4, 7)))]);
    vm.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
    assert_eq!(
        vm.xl.tables.get("sheet1").unwrap()[0].ref_range,
        ((1, 6), (4, 8))
    );
}

#[test]
fn delete_rows_on_sheet_drops_a_table_whose_range_collapses_entirely() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((3, 1), (4, 2)))]);
    vm.delete_rows_on_sheet("sheet1", 1, 10).unwrap();
    assert!(vm.xl.tables.get("sheet1").unwrap().is_empty());
}

#[test]
fn insert_rows_on_sheet_never_shifts_a_table_on_a_different_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Other");
    vm.xl
        .tables
        .insert("other".to_string(), vec![sample_table(((10, 1), (13, 3)))]);
    vm.insert_rows_on_sheet("sheet1", 1, 5).unwrap();
    assert_eq!(
        vm.xl.tables.get("other").unwrap()[0].ref_range,
        ((10, 1), (13, 3))
    );
}

#[test]
fn populate_from_sheets_threads_tables_into_the_vm() {
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: vec![sample_table(((1, 1), (4, 3)))],
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);
    let tables = vm.xl.tables.get("sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "Table1");
}

#[test]
fn populate_from_sheets_does_not_create_a_tables_entry_when_a_sheet_has_none() {
    let sheets = vec![WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    }];
    let mut vm = Vm::new();
    vm.populate_from_sheets(sheets);
    assert!(!vm.xl.tables.contains_key("sheet1"));
}

#[test]
fn rename_sheet_rekeys_tables() {
    let mut vm = Vm::new(); // "sheet1" is active by default
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert!(!vm.xl.tables.contains_key("sheet1"));
    assert_eq!(vm.xl.tables.get("renamed").unwrap().len(), 1);
}

#[test]
fn delete_sheet_clears_tables_on_a_non_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Extra");
    vm.xl
        .tables
        .insert("extra".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.delete_sheet("Extra").unwrap();
    assert!(!vm.xl.tables.contains_key("extra"));
}

#[test]
fn copy_sheet_copies_tables_and_leaves_the_source_untouched() {
    let mut vm = Vm::new();
    vm.xl
        .tables
        .insert("sheet1".to_string(), vec![sample_table(((1, 1), (4, 3)))]);
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    assert_eq!(vm.xl.tables.get("copy").unwrap().len(), 1);
    assert_eq!(vm.xl.tables.get("sheet1").unwrap().len(), 1);
}

// ── 0.16.0-C: data validation (add/remove/structural-edit shift) ────────

fn sample_dv_rule(sqref: Vec<MergeRect>) -> DataValidationRule {
    DataValidationRule {
            validation_type: "list".to_string(),
            operator: None,
            formula1: Some(r#""Yes,No""#.to_string()),
            formula2: None,
            allow_blank: true,
            show_input_message: false,
            prompt_title: None,
            prompt: None,
            show_error_message: false,
            error_style: None,
            error_title: None,
            error: None,
            sqref,
            dirty: false,
            raw_span: r#"<dataValidation type="list" allowBlank="1" sqref="E1" xr:uid="{X}"><formula1>"Yes,No"</formula1></dataValidation>"#.to_string(),
        }
}

fn sample_dv_spec(validation_type: &str) -> DataValidationSpec {
    DataValidationSpec {
        validation_type: validation_type.to_string(),
        operator: None,
        formula1: None,
        formula2: None,
        allow_blank: true,
        show_input_message: false,
        prompt_title: None,
        prompt: None,
        show_error_message: true,
        error_style: None,
        error_title: None,
        error: None,
    }
}

#[test]
fn add_data_validation_on_sheet_returns_the_new_rules_index() {
    let mut vm = Vm::new();
    let idx0 = vm.add_data_validation_on_sheet(
        "sheet1",
        vec![((1, 1), (1, 1))],
        DataValidationSpec {
            formula1: Some(r#""A,B""#.to_string()),
            ..sample_dv_spec("list")
        },
    );
    let idx1 = vm.add_data_validation_on_sheet(
        "sheet1",
        vec![((2, 1), (2, 1))],
        DataValidationSpec {
            operator: Some("greaterThan".to_string()),
            formula1: Some("0".to_string()),
            allow_blank: false,
            ..sample_dv_spec("whole")
        },
    );
    assert_eq!(idx0, 0);
    assert_eq!(idx1, 1);
    assert_eq!(vm.xl.data_validations.get("sheet1").unwrap().len(), 2);
    assert!(vm.xl.data_validations_touched.contains("sheet1"));
}

#[test]
fn add_data_validation_on_sheet_builds_a_raw_span_a_reader_can_parse_back() {
    let mut vm = Vm::new();
    vm.add_data_validation_on_sheet(
        "sheet1",
        vec![((1, 1), (5, 1))],
        DataValidationSpec {
            operator: Some("between".to_string()),
            formula1: Some("1".to_string()),
            formula2: Some("10".to_string()),
            show_input_message: true,
            prompt_title: Some("Title".to_string()),
            prompt: Some("Pick 1-10".to_string()),
            error_style: Some("stop".to_string()),
            ..sample_dv_spec("whole")
        },
    );
    let rule = &vm.xl.data_validations.get("sheet1").unwrap()[0];
    let reparsed = crate::reader::xlsx_data_validations(&format!(
        "<worksheet><dataValidations count=\"1\">{}</dataValidations></worksheet>",
        rule.raw_span
    ));
    assert_eq!(reparsed.len(), 1);
    assert_eq!(reparsed[0].validation_type, "whole");
    assert_eq!(reparsed[0].operator.as_deref(), Some("between"));
    assert_eq!(reparsed[0].formula1.as_deref(), Some("1"));
    assert_eq!(reparsed[0].formula2.as_deref(), Some("10"));
    assert_eq!(reparsed[0].prompt_title.as_deref(), Some("Title"));
    assert_eq!(reparsed[0].sqref, vec![((1, 1), (5, 1))]);
}

#[test]
fn remove_data_validation_on_sheet_removes_the_given_index() {
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![
            sample_dv_rule(vec![((1, 1), (1, 1))]),
            sample_dv_rule(vec![((2, 1), (2, 1))]),
        ],
    );
    vm.remove_data_validation_on_sheet("sheet1", 0).unwrap();
    let remaining = vm.xl.data_validations.get("sheet1").unwrap();
    assert_eq!(remaining.len(), 1);
    assert_eq!(remaining[0].sqref, vec![((2, 1), (2, 1))]);
    assert!(vm.xl.data_validations_touched.contains("sheet1"));
}

#[test]
fn remove_data_validation_on_sheet_errors_on_an_out_of_range_index() {
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((1, 1), (1, 1))])],
    );
    assert!(vm.remove_data_validation_on_sheet("sheet1", 5).is_err());
    // The one real rule is untouched by the failed attempt.
    assert_eq!(vm.xl.data_validations.get("sheet1").unwrap().len(), 1);
}

#[test]
fn shift_data_validations_for_structural_edit_shifts_sqref_and_marks_dirty() {
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((10, 5), (10, 5))])],
    );
    vm.insert_rows_on_sheet("sheet1", 1, 2).unwrap();
    let rules = vm.xl.data_validations.get("sheet1").unwrap();
    assert_eq!(rules[0].sqref, vec![((12, 5), (12, 5))]);
    assert!(rules[0].dirty);
    assert!(vm.xl.data_validations_touched.contains("sheet1"));
}

#[test]
fn shift_data_validations_for_structural_edit_leaves_an_unaffected_rule_byte_identical() {
    // An edit far from a rule's own sqref must not reorder/rebuild its raw_span --
    // same "don't touch what didn't change" discipline as TableDef's own write path.
    let mut vm = Vm::new();
    let original_span = sample_dv_rule(vec![((1, 5), (1, 5))]).raw_span;
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((1, 5), (1, 5))])],
    );
    vm.insert_rows_on_sheet("sheet1", 100, 5).unwrap();
    let rules = vm.xl.data_validations.get("sheet1").unwrap();
    assert_eq!(rules[0].sqref, vec![((1, 5), (1, 5))]);
    assert!(!rules[0].dirty);
    assert_eq!(rules[0].raw_span, original_span);
    assert!(!vm.xl.data_validations_touched.contains("sheet1"));
}

#[test]
fn shift_data_validations_for_structural_edit_drops_a_rule_whose_sqref_fully_collapses() {
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((3, 1), (4, 1))])],
    );
    vm.delete_rows_on_sheet("sheet1", 1, 10).unwrap();
    assert!(vm.xl.data_validations.get("sheet1").unwrap().is_empty());
    assert!(vm.xl.data_validations_touched.contains("sheet1"));
}

#[test]
fn shift_data_validations_for_structural_edit_keeps_a_multi_area_rules_surviving_areas() {
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((1, 1), (1, 1)), ((3, 1), (4, 1))])],
    );
    vm.delete_rows_on_sheet("sheet1", 3, 10).unwrap();
    let rules = vm.xl.data_validations.get("sheet1").unwrap();
    assert_eq!(rules.len(), 1);
    assert_eq!(rules[0].sqref, vec![((1, 1), (1, 1))]);
}

#[test]
fn rename_sheet_rekeys_data_validations_and_its_touched_marker() {
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((1, 1), (1, 1))])],
    );
    vm.xl.data_validations_touched.insert("sheet1".to_string());
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert!(!vm.xl.data_validations.contains_key("sheet1"));
    assert_eq!(vm.xl.data_validations.get("renamed").unwrap().len(), 1);
    assert!(!vm.xl.data_validations_touched.contains("sheet1"));
    assert!(vm.xl.data_validations_touched.contains("renamed"));
}

#[test]
fn delete_sheet_clears_data_validations_on_a_non_active_sheet() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Extra");
    vm.xl.data_validations.insert(
        "extra".to_string(),
        vec![sample_dv_rule(vec![((1, 1), (1, 1))])],
    );
    vm.xl.data_validations_touched.insert("extra".to_string());
    vm.delete_sheet("Extra").unwrap();
    assert!(!vm.xl.data_validations.contains_key("extra"));
    assert!(!vm.xl.data_validations_touched.contains("extra"));
}

#[test]
fn copy_sheet_copies_data_validations_and_marks_the_copy_touched() {
    // The copy has no original worksheet XML of its own to fall back to, so it must
    // be marked touched unconditionally (see `copy_sheet`'s own doc comment) even
    // though the source sheet itself may be untouched.
    let mut vm = Vm::new();
    vm.xl.data_validations.insert(
        "sheet1".to_string(),
        vec![sample_dv_rule(vec![((1, 1), (1, 1))])],
    );
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    assert_eq!(vm.xl.data_validations.get("copy").unwrap().len(), 1);
    assert_eq!(vm.xl.data_validations.get("sheet1").unwrap().len(), 1);
    assert!(vm.xl.data_validations_touched.contains("copy"));
    assert!(!vm.xl.data_validations_touched.contains("sheet1"));
}

fn bare_autofilter(ref_range: MergeRect) -> AutoFilterDef {
    AutoFilterDef {
        ref_range,
        columns: Vec::new(),
    }
}

fn values_filter_column(col_offset: u32, values: &[&str]) -> FilterColumn {
    FilterColumn {
        col_offset,
        hidden_button: false,
        show_button: true,
        criteria: FilterCriteria::Values(values.iter().map(|s| s.to_string()).collect()),
        raw_span: None,
        dirty: false,
    }
}

#[test]
fn add_autofilter_on_sheet_replaces_any_existing_one() {
    let mut vm = Vm::new();
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (10, 3)));
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (20, 5)));
    let af = vm.xl.autofilters.get("sheet1").unwrap();
    assert_eq!(af.ref_range, ((1, 1), (20, 5)));
    assert!(af.columns.is_empty());
    assert!(vm.xl.autofilters_touched.contains("sheet1"));
}

#[test]
fn remove_autofilter_on_sheet_is_a_no_op_when_none_exists() {
    let mut vm = Vm::new();
    vm.remove_autofilter_on_sheet("sheet1");
    assert!(!vm.xl.autofilters_touched.contains("sheet1"));
}

#[test]
fn remove_autofilter_on_sheet_reveals_every_hidden_data_row_in_range() {
    let mut vm = Vm::new();
    vm.xl
        .autofilters
        .insert("sheet1".to_string(), bare_autofilter(((1, 1), (5, 1))));
    for row in 2..=5 {
        vm.set_row_hidden_on_sheet("sheet1", row, true);
    }
    vm.remove_autofilter_on_sheet("sheet1");
    assert!(!vm.xl.autofilters.contains_key("sheet1"));
    assert!(vm.hidden_rows_on_sheet("sheet1").is_empty());
}

#[test]
fn set_filter_column_on_sheet_errors_without_an_autofilter() {
    let mut vm = Vm::new();
    assert!(
        vm.set_filter_column_on_sheet("sheet1", 0, FilterCriteria::Blank)
            .is_err()
    );
}

#[test]
fn set_filter_column_on_sheet_errors_on_an_out_of_range_offset() {
    let mut vm = Vm::new();
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (5, 3))); // 3 columns: offsets 0-2
    assert!(
        vm.set_filter_column_on_sheet("sheet1", 3, FilterCriteria::Blank)
            .is_err()
    );
}

#[test]
fn set_filter_column_on_sheet_replaces_existing_criteria_on_the_same_column() {
    let mut vm = Vm::new();
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (5, 1)));
    vm.set_filter_column_on_sheet("sheet1", 0, FilterCriteria::Blank)
        .unwrap();
    vm.set_filter_column_on_sheet("sheet1", 0, FilterCriteria::Values(vec!["X".to_string()]))
        .unwrap();
    let af = vm.xl.autofilters.get("sheet1").unwrap();
    assert_eq!(af.columns.len(), 1);
    assert_eq!(
        af.columns[0].criteria,
        FilterCriteria::Values(vec!["X".to_string()])
    );
}

#[test]
fn set_table_filter_column_on_sheet_errors_without_an_autofilter() {
    let mut vm = Vm::new();
    let mut t = sample_table(((1, 1), (4, 1)));
    t.auto_filter_ref = None;
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    assert!(
        vm.set_table_filter_column_on_sheet("sheet1", "Table1", 0, FilterCriteria::Blank)
            .is_err()
    );
}

#[test]
fn set_table_filter_column_on_sheet_errors_on_an_out_of_range_offset() {
    let mut vm = Vm::new();
    let mut t = sample_table(((1, 1), (4, 3))); // 3 columns: offsets 0-2
    t.auto_filter_ref = Some(((1, 1), (4, 3)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    assert!(
        vm.set_table_filter_column_on_sheet("sheet1", "Table1", 3, FilterCriteria::Blank)
            .is_err()
    );
}

#[test]
fn set_table_filter_column_on_sheet_errors_on_an_unknown_table_name() {
    let mut vm = Vm::new();
    let mut t = sample_table(((1, 1), (4, 1)));
    t.auto_filter_ref = Some(((1, 1), (4, 1)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    assert!(
        vm.set_table_filter_column_on_sheet("sheet1", "NoSuchTable", 0, FilterCriteria::Blank)
            .is_err()
    );
}

#[test]
fn set_table_filter_column_on_sheet_replaces_existing_criteria_on_the_same_column() {
    let mut vm = Vm::new();
    let mut t = sample_table(((1, 1), (4, 1)));
    t.auto_filter_ref = Some(((1, 1), (4, 1)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    vm.set_table_filter_column_on_sheet("sheet1", "Table1", 0, FilterCriteria::Blank)
        .unwrap();
    vm.set_table_filter_column_on_sheet(
        "sheet1",
        "Table1",
        0,
        FilterCriteria::Values(vec!["X".to_string()]),
    )
    .unwrap();
    let cols = &vm.xl.tables.get("sheet1").unwrap()[0].autofilter_columns;
    assert_eq!(cols.len(), 1);
    assert_eq!(
        cols[0].criteria,
        FilterCriteria::Values(vec!["X".to_string()])
    );
}

#[test]
fn set_table_filter_column_on_sheet_hides_rows_reusing_the_shared_evaluation_engine() {
    // Same fixture shape as set_equality_filter_hides_rows_that_do_not_match_any_value
    // (standalone) -- proves table-embedded filtering reuses evaluate_and_hide_rows,
    // not a duplicate implementation.
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    for (row, val) in [(1, "Header"), (2, "A"), (3, "B"), (4, "C")] {
        vm.cells_mut().insert(
            (row, 1),
            CellContent {
                formula: None,
                value: Variant::Str(val.to_string().into()),
            },
        );
    }
    let mut t = sample_table(((1, 1), (4, 1)));
    t.auto_filter_ref = Some(((1, 1), (4, 1)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    vm.set_table_filter_column_on_sheet(
        "sheet1",
        "Table1",
        0,
        FilterCriteria::Values(vec!["A".to_string(), "C".to_string()]),
    )
    .unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3]);
}

#[test]
fn clear_table_filter_column_on_sheet_removes_criteria_and_reevaluates() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    for (row, val) in [(1, "Header"), (2, "A"), (3, "B")] {
        vm.cells_mut().insert(
            (row, 1),
            CellContent {
                formula: None,
                value: Variant::Str(val.to_string().into()),
            },
        );
    }
    let mut t = sample_table(((1, 1), (3, 1)));
    t.auto_filter_ref = Some(((1, 1), (3, 1)));
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    vm.set_table_filter_column_on_sheet(
        "sheet1",
        "Table1",
        0,
        FilterCriteria::Values(vec!["A".to_string()]),
    )
    .unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3]);
    vm.clear_table_filter_column_on_sheet("sheet1", "Table1", 0)
        .unwrap();
    assert!(vm.hidden_rows_on_sheet("sheet1").is_empty());
    assert!(
        vm.xl.tables.get("sheet1").unwrap()[0]
            .autofilter_columns
            .is_empty()
    );
}

#[test]
fn shift_tables_for_structural_edit_renumbers_a_filter_columns_offset_on_column_insert() {
    let mut vm = Vm::new();
    let mut t = table_with_columns(&["A", "B", "C"], ((1, 1), (4, 3)));
    t.auto_filter_ref = Some(((1, 1), (4, 3)));
    t.autofilter_columns = vec![values_filter_column(1, &["X"])]; // column "B", offset 1
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    // Insert a column before B (at column 2) -- B's absolute column shifts right,
    // so its filter's relative offset should stay 1 relative to the unchanged ref
    // left edge, but the NEW column at offset 1 pushes the old B to offset 2.
    vm.insert_cols_on_sheet("sheet1", 2, 1).unwrap();
    let cols = &vm.xl.tables.get("sheet1").unwrap()[0].autofilter_columns;
    assert_eq!(cols.len(), 1);
    assert_eq!(cols[0].col_offset, 2);
}

#[test]
fn shift_tables_for_structural_edit_drops_a_filter_column_whose_own_column_is_deleted() {
    let mut vm = Vm::new();
    let mut t = table_with_columns(&["A", "B", "C"], ((1, 1), (4, 3)));
    t.auto_filter_ref = Some(((1, 1), (4, 3)));
    t.autofilter_columns = vec![values_filter_column(1, &["X"])]; // column "B"
    vm.xl.tables.insert("sheet1".to_string(), vec![t]);
    vm.delete_cols_on_sheet("sheet1", 2, 1).unwrap(); // delete column B itself
    assert!(
        vm.xl.tables.get("sheet1").unwrap()[0]
            .autofilter_columns
            .is_empty()
    );
}

#[test]
fn set_equality_filter_hides_rows_that_do_not_match_any_value() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    for (row, val) in [(1, "Header"), (2, "A"), (3, "B"), (4, "C")] {
        vm.cells_mut().insert(
            (row, 1),
            CellContent {
                formula: None,
                value: Variant::Str(val.to_string().into()),
            },
        );
    }
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (4, 1)));
    vm.set_filter_column_on_sheet(
        "sheet1",
        0,
        FilterCriteria::Values(vec!["A".to_string(), "C".to_string()]),
    )
    .unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3]);
}

#[test]
fn reapply_autofilter_hide_state_combines_columns_via_and() {
    // Two columns both active: col0 keeps "A"/"B", col1 keeps values > 5. A row
    // must pass BOTH to stay visible.
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    let rows: [(&str, f64); 4] = [("A", 10.0), ("A", 1.0), ("B", 10.0), ("C", 10.0)];
    for (i, (name, num)) in rows.iter().enumerate() {
        let row = i as u32 + 2;
        vm.cells_mut().insert(
            (row, 1),
            CellContent {
                formula: None,
                value: Variant::Str(name.to_string().into()),
            },
        );
        vm.cells_mut().insert(
            (row, 2),
            CellContent {
                formula: None,
                value: Variant::Float(*num),
            },
        );
    }
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (5, 2)));
    vm.set_filter_column_on_sheet(
        "sheet1",
        0,
        FilterCriteria::Values(vec!["A".to_string(), "B".to_string()]),
    )
    .unwrap();
    vm.set_filter_column_on_sheet(
        "sheet1",
        1,
        FilterCriteria::Custom {
            op1: "greaterThan".to_string(),
            val1: "5".to_string(),
            and: true,
            op2: None,
            val2: None,
        },
    )
    .unwrap();
    // Row 2 (A, 10) passes both; row 3 (A, 1) fails col1; row 4 (B, 10) passes
    // both; row 5 (C, 10) fails col0.
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![3, 5]);

    // Clearing col1's filter must reveal row 3 (which only ever failed col1),
    // while row 5 stays hidden (still fails col0) -- proves this is a full
    // re-evaluation, not an incremental per-column toggle.
    vm.clear_filter_column_on_sheet("sheet1", 1).unwrap();
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![5]);
}

#[test]
fn filter_column_matches_values_is_exact_text_match_against_any_entry() {
    let c = FilterCriteria::Values(vec!["A".to_string(), "B".to_string()]);
    assert!(filter_column_matches(&c, &Variant::Str("A".into())));
    assert!(!filter_column_matches(&c, &Variant::Str("C".into())));
}

#[test]
fn filter_column_matches_blank_accepts_empty_and_empty_string() {
    assert!(filter_column_matches(
        &FilterCriteria::Blank,
        &Variant::Empty
    ));
    assert!(filter_column_matches(
        &FilterCriteria::Blank,
        &Variant::Str(String::new().into())
    ));
    assert!(!filter_column_matches(
        &FilterCriteria::Blank,
        &Variant::Str("x".into())
    ));
}

#[test]
fn filter_column_matches_custom_numeric_comparison() {
    let c = FilterCriteria::Custom {
        op1: "greaterThanOrEqual".to_string(),
        val1: "10".to_string(),
        and: true,
        op2: None,
        val2: None,
    };
    assert!(filter_column_matches(&c, &Variant::Float(10.0)));
    assert!(!filter_column_matches(&c, &Variant::Float(9.0)));
}

#[test]
fn filter_column_matches_custom_falls_back_to_text_when_not_numeric() {
    let c = FilterCriteria::Custom {
        op1: "equal".to_string(),
        val1: "apple".to_string(),
        and: true,
        op2: None,
        val2: None,
    };
    assert!(filter_column_matches(&c, &Variant::Str("apple".into())));
    assert!(!filter_column_matches(&c, &Variant::Str("pear".into())));
}

#[test]
fn filter_column_matches_custom_or_combination() {
    let c = FilterCriteria::Custom {
        op1: "equal".to_string(),
        val1: "1".to_string(),
        and: false,
        op2: Some("equal".to_string()),
        val2: Some("5".to_string()),
    };
    assert!(filter_column_matches(&c, &Variant::Float(1.0)));
    assert!(filter_column_matches(&c, &Variant::Float(5.0)));
    assert!(!filter_column_matches(&c, &Variant::Float(3.0)));
}

#[test]
fn filter_column_matches_date_group_wildcards_absent_fields() {
    // month=1 alone matches any January, any year.
    let c = FilterCriteria::DateGroup(vec![DateGroupItem {
        year: None,
        month: Some(1),
        day: None,
        hour: None,
        minute: None,
        second: None,
        date_time_grouping: "month".to_string(),
    }]);
    // Serial 45292 = 2024-01-15 (a real Excel serial date).
    assert!(filter_column_matches(&c, &Variant::Float(45292.0)));
    // Serial 45323 = 2024-02-15 -- wrong month.
    assert!(!filter_column_matches(&c, &Variant::Float(45323.0)));
}

#[test]
fn reapply_autofilter_hide_state_top10_keeps_the_highest_n_values() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    for (i, val) in [10.0, 20.0, 30.0, 40.0, 50.0].iter().enumerate() {
        vm.cells_mut().insert(
            (i as u32 + 2, 1),
            CellContent {
                formula: None,
                value: Variant::Float(*val),
            },
        );
    }
    vm.add_autofilter_on_sheet("sheet1", ((1, 1), (6, 1)));
    vm.set_filter_column_on_sheet(
        "sheet1",
        0,
        FilterCriteria::Top10 {
            top: true,
            percent: false,
            val: 2.0,
        },
    )
    .unwrap();
    // Only the top 2 values (40, 50 -- rows 5, 6) stay visible.
    assert_eq!(vm.hidden_rows_on_sheet("sheet1"), vec![2, 3, 4]);
}

#[test]
fn shift_autofilters_for_structural_edit_row_insert_shifts_ref_not_col_offset() {
    let mut vm = Vm::new();
    vm.xl.autofilters.insert(
        "sheet1".to_string(),
        AutoFilterDef {
            ref_range: ((1, 1), (10, 3)),
            columns: vec![values_filter_column(1, &["X"])],
        },
    );
    vm.shift_autofilters_for_structural_edit(
        "sheet1",
        formula::RefAxis::Row,
        formula::StructuralEdit::insert(formula::RefAxis::Row, 5, 2),
    );
    let af = vm.xl.autofilters.get("sheet1").unwrap();
    assert_eq!(af.ref_range, ((1, 1), (12, 3)));
    assert_eq!(af.columns[0].col_offset, 1);
    assert!(!af.columns[0].dirty);
    assert!(vm.xl.autofilters_touched.contains("sheet1"));
}

#[test]
fn shift_autofilters_for_structural_edit_col_insert_before_range_preserves_relative_offset() {
    // Insert entirely BEFORE the autofilter's own range: both ref corners and
    // every column's absolute position shift by the same delta, so relative
    // col_offset values must come out unchanged.
    let mut vm = Vm::new();
    vm.xl.autofilters.insert(
        "sheet1".to_string(),
        AutoFilterDef {
            ref_range: ((1, 5), (10, 7)),
            columns: vec![values_filter_column(1, &["X"])],
        },
    );
    vm.shift_autofilters_for_structural_edit(
        "sheet1",
        formula::RefAxis::Col,
        formula::StructuralEdit::insert(formula::RefAxis::Col, 1, 2),
    );
    let af = vm.xl.autofilters.get("sheet1").unwrap();
    assert_eq!(af.ref_range, ((1, 7), (10, 9)));
    assert_eq!(af.columns[0].col_offset, 1);
}

#[test]
fn shift_autofilters_for_structural_edit_col_insert_inside_range_renumbers_offset() {
    // Insert a column INSIDE the range, before the filtered column: ref's right
    // edge grows, the filtered column's absolute position moves right, so its
    // offset relative to the (unchanged) left edge must grow by the insert count.
    let mut vm = Vm::new();
    vm.xl.autofilters.insert(
        "sheet1".to_string(),
        AutoFilterDef {
            ref_range: ((1, 1), (10, 3)),
            columns: vec![values_filter_column(2, &["X"])], // absolute col 3
        },
    );
    vm.shift_autofilters_for_structural_edit(
        "sheet1",
        formula::RefAxis::Col,
        formula::StructuralEdit::insert(formula::RefAxis::Col, 2, 1),
    );
    let af = vm.xl.autofilters.get("sheet1").unwrap();
    assert_eq!(af.ref_range, ((1, 1), (10, 4)));
    assert_eq!(af.columns[0].col_offset, 3); // absolute col 4, ref c1 still 1
    assert!(af.columns[0].dirty);
}

#[test]
fn shift_autofilters_for_structural_edit_col_delete_drops_the_targeted_column() {
    let mut vm = Vm::new();
    vm.xl.autofilters.insert(
        "sheet1".to_string(),
        AutoFilterDef {
            ref_range: ((1, 1), (10, 3)),
            columns: vec![
                values_filter_column(0, &["X"]), // absolute col 1
                values_filter_column(1, &["Y"]), // absolute col 2 -- deleted
            ],
        },
    );
    vm.shift_autofilters_for_structural_edit(
        "sheet1",
        formula::RefAxis::Col,
        formula::StructuralEdit::Delete { at: 2, count: 1 },
    );
    let af = vm.xl.autofilters.get("sheet1").unwrap();
    assert_eq!(af.columns.len(), 1);
    assert_eq!(af.columns[0].col_offset, 0);
}

#[test]
fn shift_autofilters_for_structural_edit_drops_the_whole_autofilter_when_ref_collapses() {
    let mut vm = Vm::new();
    vm.xl
        .autofilters
        .insert("sheet1".to_string(), bare_autofilter(((5, 1), (5, 3))));
    vm.shift_autofilters_for_structural_edit(
        "sheet1",
        formula::RefAxis::Row,
        formula::StructuralEdit::Delete { at: 5, count: 1 },
    );
    assert!(!vm.xl.autofilters.contains_key("sheet1"));
    assert!(vm.xl.autofilters_touched.contains("sheet1"));
}

#[test]
fn remove_sheet_clears_autofilters() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    vm.ensure_sheet("Sheet2");
    vm.active_sheet = "sheet2".to_string();
    vm.xl
        .autofilters
        .insert("sheet1".to_string(), bare_autofilter(((1, 1), (5, 1))));
    vm.xl.autofilters_touched.insert("sheet1".to_string());
    vm.delete_sheet("Sheet1").unwrap();
    assert!(!vm.xl.autofilters.contains_key("sheet1"));
    assert!(!vm.xl.autofilters_touched.contains("sheet1"));
}

#[test]
fn rename_sheet_rekeys_autofilters() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    vm.xl
        .autofilters
        .insert("sheet1".to_string(), bare_autofilter(((1, 1), (5, 1))));
    vm.xl.autofilters_touched.insert("sheet1".to_string());
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert!(!vm.xl.autofilters.contains_key("sheet1"));
    assert!(vm.xl.autofilters.contains_key("renamed"));
    assert!(vm.xl.autofilters_touched.contains("renamed"));
}

#[test]
fn copy_sheet_copies_autofilter_and_marks_touched() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet1");
    vm.xl
        .autofilters
        .insert("sheet1".to_string(), bare_autofilter(((1, 1), (5, 1))));
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    assert!(vm.xl.autofilters.contains_key("copy"));
    assert!(vm.xl.autofilters_touched.contains("copy"));
}

#[test]
fn populate_from_sheets_threads_autofilter_into_the_vm() {
    let mut sheet = WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: Vec::new(),
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: Some(bare_autofilter(((1, 1), (5, 1)))),
    };
    sheet.autofilter.as_mut().unwrap().ref_range = ((1, 1), (5, 1));
    let mut vm = Vm::new();
    vm.populate_from_sheets(vec![sheet]);
    assert_eq!(
        vm.xl.autofilters.get("sheet1").unwrap().ref_range,
        ((1, 1), (5, 1))
    );
    // Freshly loaded data is never pre-marked touched -- an untouched sheet must
    // pass through its original fragment byte-identical.
    assert!(!vm.xl.autofilters_touched.contains("sheet1"));
}

#[test]
fn populate_from_sheets_threads_data_validations_into_the_vm() {
    let mut sheet = WorkbookSheet {
        name: "Sheet1".to_string(),
        cells: HashMap::new(),
        sheet_id: None,
        workbook_rel_id: None,
        source_part_name: None,
        merged_ranges: Vec::new(),
        hidden_rows: Vec::new(),
        hidden_columns: Vec::new(),
        raw_style_indices: HashMap::new(),
        formulas: HashMap::new(),
        cell_number_formats: HashMap::new(),
        sheet_state: None,
        row_heights: HashMap::new(),
        column_widths: Vec::new(),
        row_styles: HashMap::new(),
        column_styles: Vec::new(),
        tables: Vec::new(),
        data_validations: vec![sample_dv_rule(vec![((1, 1), (1, 1))])],
        conditional_format_ranges: Vec::new(),
        comment_cells: Vec::new(),
        comment_notes: Vec::new(),
        autofilter: None,
    };
    sheet.data_validations[0].dirty = false;
    let mut vm = Vm::new();
    vm.populate_from_sheets(vec![sheet]);
    let rules = vm.xl.data_validations.get("sheet1").unwrap();
    assert_eq!(rules.len(), 1);
    assert_eq!(rules[0].validation_type, "list");
    // Freshly loaded data is never pre-marked touched -- an untouched sheet must
    // pass through its original fragment byte-identical.
    assert!(!vm.xl.data_validations_touched.contains("sheet1"));
}

#[test]
fn class_properties_object_fields_arguments_arrays_and_terminate_work_together() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Private stored As Long\n",
        "Public Property Get Value() As Long\n",
        "    Value = stored\n",
        "End Property\n",
        "Public Property Let Value(ByVal newValue As Long)\n",
        "    stored = newValue\n",
        "End Property\n",
        "Private Sub Class_Terminate()\n",
        "    terminated = terminated + 1\n",
        "End Sub\n",
    ))
    .unwrap();
    let holder = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Holder\"\n",
        "Private storedChild As Child\n",
        "Public Property Set Child(ByVal value As Child)\n",
        "    Set storedChild = value\n",
        "End Property\n",
        "Public Property Get Child() As Child\n",
        "    Set Child = storedChild\n",
        "End Property\n",
        "Public Function ReadFrom(ByVal value As Child) As Long\n",
        "    ReadFrom = value.Value\n",
        "End Function\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    terminated = 0\n",
        "    Set item = New Child\n",
        "    item.Value = 41\n",
        "    Set box = New Holder\n",
        "    Set box.Child = item\n",
        "    Set alias = box.Child\n",
        "    result = box.ReadFrom(alias)\n",
        "    Dim objects() As Child\n",
        "    ReDim objects(1 To 2, 3 To 4)\n",
        "    Set objects(1, 3) = item\n",
        "    ReDim Preserve objects(1 To 2, 3 To 5)\n",
        "    Set fetched = objects(1, 3)\n",
        "    arrayResult = fetched.Value\n",
        "    Set item = Nothing\n",
        "    Set alias = Nothing\n",
        "    Set fetched = Nothing\n",
        "    Erase objects\n",
        "    Set box = Nothing\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("holder".to_string(), holder),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(41));
    assert_eq!(vm.variables["arrayresult"], Variant::Integer(41));
    assert_eq!(vm.variables["terminated"], Variant::Integer(1));
    assert!(vm.vba.class_instances.is_empty());
}

#[test]
fn class_method_byref_argument_writes_back_to_caller() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Sub Increment(ByRef value As Long)\n",
        "    value = value + 1\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             total = 4\n\
             Call worker.Increment(total)\n\
             result = total\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn scalar_byref_property_lvalue_round_trips_through_get_and_let() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Private backing As Long\n",
        "Public Property Get Score() As Long\n",
        "    Score = backing\n",
        "End Property\n",
        "Public Property Let Score(ByVal newValue As Long)\n",
        "    backing = newValue\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             worker.Score = 2\n\
             Call Shift(worker.Score)\n\
             result = worker.Score\n\
             End Sub\n\
             Sub Shift(ByRef value As Long)\n\
             value = value + 3\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn property_let_byref_value_writes_back_to_the_assigned_expression() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Property Let Value(ByRef newValue As Long)\n",
        "    newValue = newValue + 1\n",
        "End Property\n",
    ))
    .unwrap();
    assert!(matches!(
        worker.properties[0].param_modes[0],
        ParamMode::ByRef
    ));
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             total = 4\n\
             worker.Value = total\n\
             result = total\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn property_set_byref_value_writes_back_to_the_assigned_object_variable() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let holder = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Holder\"\n",
        "Public Property Set Item(ByRef value As Child)\n",
        "    Set value = New Child\n",
        "    value.Value = 99\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set box = New Holder\n\
             Set item = New Child\n\
             Set box.Item = item\n\
             result = item.Value\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[
            ("Child".to_string(), child),
            ("Holder".to_string(), holder),
            ("Main".to_string(), main),
        ],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(99));
}

#[test]
fn property_get_byref_argument_writes_back_to_caller() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Property Get Bump(ByRef value As Long) As Long\n",
        "    value = value + 1\n",
        "    Bump = value\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             total = 4\n\
             result = worker.Bump(total)\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["total"], Variant::Integer(5));
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn class_function_byref_argument_writes_back_to_caller() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Function Bump(ByRef value As Long) As Long\n",
        "    value = value + 1\n",
        "    Bump = value\n",
        "End Function\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             total = 4\n\
             result = worker.Bump(total)\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["total"], Variant::Integer(5));
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn class_function_named_optional_argument_preserves_missing_state() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Function Total(Optional first As Long = 3, Optional second As Long = 4) As Long\n",
        "    Cells(1, 1).Value = IsMissing(first)\n",
        "    Total = first + second\n",
        "End Function\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             result = worker.Total(SECOND:=9)\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Boolean(true));
    assert_eq!(vm.variables["result"], Variant::Integer(12));
}

#[test]
fn property_get_optional_byref_literal_uses_a_temporary_value() {
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Property Get Bump(Optional value As Long = 2) As Long\n",
        "    Bump = value + 1\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             result = worker.Bump(5)\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(6));
}

#[test]
fn object_property_get_byref_argument_writes_back_to_caller() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Property Get Value(ByRef offset As Long) As Long\n",
        "    offset = offset + 2\n",
        "    Value = offset\n",
        "End Property\n",
    ))
    .unwrap();
    let holder = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Holder\"\n",
        "Public Property Get Child() As Child\n",
        "    Set Child = New Child\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set holder = New Holder\n\
             Set child = holder.Child\n\
             offset = 3\n\
             result = child.Value(offset)\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[
            ("Child".to_string(), child),
            ("Holder".to_string(), holder),
            ("Main".to_string(), main),
        ],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["offset"], Variant::Integer(5));
    assert_eq!(vm.variables["result"], Variant::Integer(5));
}

#[test]
fn property_get_named_call_preserves_an_omitted_optional_index() {
    let worker = parser::parse(concat!(
            "VERSION 1.0 CLASS\n",
            "Attribute VB_Name = \"Worker\"\n",
            "Public Property Get Bump(Optional first As Long = 3, Optional second As Long = 4) As Long\n",
            "    Cells(1, 1).Value = IsMissing(first)\n",
            "    Bump = first + second\n",
            "End Property\n",
        ))
        .unwrap();
    let main = parser::parse(
        "Sub Main()\n\
             Set worker = New Worker\n\
             result = worker.Bump(second:=9)\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Worker".to_string(), worker), ("Main".to_string(), main)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(12));
    assert_eq!(vm.get_cell(1, 1), Variant::Boolean(true));
}

#[test]
fn implements_binds_prefixed_member_and_checks_contract() {
    let interface = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"IWorker\"\n",
        "Public Sub Run(ByVal value As Long)\n",
        "End Sub\n",
    ))
    .unwrap();
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Implements IWorker\n",
        "Private Sub IWorker_Run(ByVal value As Long)\n",
        "    Cells(1, 1).Value = value\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim worker As IWorker\n",
        "    Set worker = New Worker\n",
        "    Call worker.Run(9)\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("iworker".to_string(), interface),
        ("worker".to_string(), worker),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(9));
}

#[test]
fn indexed_scalar_and_object_properties_bind_index_arguments() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let holder = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Holder\"\n",
        "Private firstChild As Child\n",
        "Private secondChild As Child\n",
        "Private firstScore As Long\n",
        "Private secondScore As Long\n",
        "Public Property Set Item(ByVal index As Long, ByVal value As Child)\n",
        "    If index = 1 Then\n",
        "        Set firstChild = value\n",
        "    Else\n",
        "        Set secondChild = value\n",
        "    End If\n",
        "End Property\n",
        "Public Property Get Item(ByVal index As Long) As Child\n",
        "    If index = 1 Then\n",
        "        Set Item = firstChild\n",
        "    Else\n",
        "        Set Item = secondChild\n",
        "    End If\n",
        "End Property\n",
        "Public Property Let Score(ByVal index As Long, ByVal value As Long)\n",
        "    If index = 1 Then\n",
        "        firstScore = value\n",
        "    Else\n",
        "        secondScore = value\n",
        "    End If\n",
        "End Property\n",
        "Public Property Get Score(ByVal index As Long) As Long\n",
        "    If index = 1 Then\n",
        "        Score = firstScore\n",
        "    Else\n",
        "        Score = secondScore\n",
        "    End If\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim box As New Holder\n",
        "    Dim child As New Child\n",
        "    child.Value = 73\n",
        "    Set box.Item(2) = child\n",
        "    Set fetched = box.Item(2)\n",
        "    box.Score(1) = 27\n",
        "    objectResult = fetched.Value\n",
        "    scalarResult = box.Score(1)\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("holder".to_string(), holder),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["objectresult"], Variant::Integer(73));
    assert_eq!(vm.variables["scalarresult"], Variant::Integer(27));
}

#[test]
fn object_returning_class_function_accepts_typed_arguments() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let factory = parser::parse(concat!(
            "VERSION 1.0 CLASS\n",
            "Attribute VB_Name = \"Factory\"\n",
            "Public Function Choose(ByVal first As Child, ByVal second As Child, ByVal useSecond As Boolean) As Child\n",
            "    If useSecond Then\n",
            "        Set Choose = second\n",
            "    Else\n",
            "        Set Choose = first\n",
            "    End If\n",
            "End Function\n",
        ))
        .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim factory As New Factory\n",
        "    Dim first As New Child\n",
        "    Dim second As New Child\n",
        "    first.Value = 11\n",
        "    second.Value = 29\n",
        "    Set chosen = factory.Choose(first, second, True)\n",
        "    result = chosen.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("factory".to_string(), factory),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(29));
}

#[test]
fn object_returning_class_function_writes_back_scalar_byref_argument() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
    ))
    .unwrap();
    let factory = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Factory\"\n",
        "Public Function Make(ByRef value As Long) As Child\n",
        "    value = value + 1\n",
        "    Set Make = New Child\n",
        "End Function\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim factory As New Factory\n",
        "    total = 4\n",
        "    Set child = factory.Make(total)\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("factory".to_string(), factory),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["total"], Variant::Integer(5));
}

#[test]
fn object_returning_class_function_writes_back_object_byref_argument() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let factory = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Factory\"\n",
        "Public Function Replace(ByRef value As Child) As Child\n",
        "    Set value = New Child\n",
        "    value.Value = 7\n",
        "    Set Replace = value\n",
        "End Function\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim factory As New Factory\n",
        "    Dim current As New Child\n",
        "    Set replaced = factory.Replace(current)\n",
        "    result = current.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("factory".to_string(), factory),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(7));
}

#[test]
fn class_sub_writes_back_object_byref_argument() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let factory = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Factory\"\n",
        "Public Sub Replace(ByRef value As Child)\n",
        "    Set value = New Child\n",
        "    value.Value = 8\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim factory As New Factory\n",
        "    Dim current As New Child\n",
        "    Call factory.Replace(current)\n",
        "    result = current.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("factory".to_string(), factory),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(8));
}

#[test]
fn nested_object_byref_calls_do_not_clobber_same_named_outer_parameter() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Sub Replace(ByRef value As Child)\n",
        "    Set value = New Child\n",
        "    value.Value = 8\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Outer(ByRef value As Child, ByRef worker As Worker)\n",
        "    Set other = New Child\n",
        "    Call worker.Replace(other)\n",
        "    value.Value = value.Value + 1\n",
        "End Sub\n",
        "Sub Main()\n",
        "    Dim current As New Child\n",
        "    current.Value = 5\n",
        "    Dim worker As New Worker\n",
        "    Call Outer(current, worker)\n",
        "    result = current.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("child".to_string(), child),
        ("worker".to_string(), worker),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(6));
}

#[test]
fn standard_function_binds_object_arguments_and_writes_back_byref() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Function ReplaceValue(ByRef value As Child) As Long\n",
        "    Set value = New Child\n",
        "    value.Value = 11\n",
        "    ReplaceValue = value.Value\n",
        "End Function\n",
        "Sub Main()\n",
        "    Dim current As New Child\n",
        "    result = ReplaceValue(current)\n",
        "    after = current.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![("main".to_string(), main), ("child".to_string(), child)];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(11));
    assert_eq!(vm.variables["after"], Variant::Integer(11));
}

#[test]
fn standard_object_returning_function_is_bound_through_set() {
    let child = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Child\"\n",
        "Public Value As Long\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Function MakeChild(ByVal source As Child) As Child\n",
        "    Set MakeChild = New Child\n",
        "    MakeChild.Value = source.Value + 1\n",
        "End Function\n",
        "Sub Main()\n",
        "    Dim source As New Child\n",
        "    source.Value = 4\n",
        "    Set result = MakeChild(source)\n",
        "    observed = result.Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![("main".to_string(), main), ("child".to_string(), child)];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.variables["observed"], Variant::Integer(5));
}

#[test]
fn interface_variables_use_interface_members_while_concrete_variables_use_direct_members() {
    let interface = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"IRouter\"\n",
        "Public Sub Run(ByVal value As Long)\n",
        "End Sub\n",
        "Public Function Label(ByVal value As Long) As Long\n",
        "End Function\n",
        "Public Property Get Item(ByVal index As Long) As Long\n",
        "End Property\n",
    ))
    .unwrap();
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Implements IRouter\n",
        "Public Sub Run(ByVal value As Long)\n",
        "    Cells(1, 1).Value = 100 + value\n",
        "End Sub\n",
        "Private Sub IRouter_Run(ByVal value As Long)\n",
        "    Cells(2, 1).Value = 200 + value\n",
        "End Sub\n",
        "Public Function Label(ByVal value As Long) As Long\n",
        "    Label = 300 + value\n",
        "End Function\n",
        "Private Function IRouter_Label(ByVal value As Long) As Long\n",
        "    IRouter_Label = 400 + value\n",
        "End Function\n",
        "Public Property Get Item(ByVal index As Long) As Long\n",
        "    Item = 500 + index\n",
        "End Property\n",
        "Private Property Get IRouter_Item(ByVal index As Long) As Long\n",
        "    IRouter_Item = 600 + index\n",
        "End Property\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim viaInterface As IRouter\n",
        "    Set viaInterface = New Worker\n",
        "    Call viaInterface.Run(1)\n",
        "    interfaceFunction = viaInterface.Label(2)\n",
        "    interfaceProperty = viaInterface.Item(3)\n",
        "    With viaInterface\n",
        "        .Run 7\n",
        "        withFunction = .Label(8)\n",
        "        withProperty = .Item(9)\n",
        "    End With\n",
        "    Dim concrete As Worker\n",
        "    Set concrete = viaInterface\n",
        "    Call concrete.Run(4)\n",
        "    concreteFunction = concrete.Label(5)\n",
        "    concreteProperty = concrete.Item(6)\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("irouter".to_string(), interface),
        ("worker".to_string(), worker),
    ];
    let mut vm = Vm::new();
    vm.run_sub_multi(&modules, "Main").unwrap();
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(207));
    assert_eq!(vm.variables["interfacefunction"], Variant::Integer(402));
    assert_eq!(vm.variables["interfaceproperty"], Variant::Integer(603));
    assert_eq!(vm.variables["withfunction"], Variant::Integer(408));
    assert_eq!(vm.variables["withproperty"], Variant::Integer(609));
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(104));
    assert_eq!(vm.variables["concretefunction"], Variant::Integer(305));
    assert_eq!(vm.variables["concreteproperty"], Variant::Integer(506));
}

#[test]
fn interface_variable_rejects_members_outside_the_interface_contract() {
    let interface = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"IRouter\"\n",
        "Public Sub Run()\n",
        "End Sub\n",
    ))
    .unwrap();
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Implements IRouter\n",
        "Private Sub IRouter_Run()\n",
        "End Sub\n",
        "Public Sub ConcreteOnly()\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim route As IRouter\n",
        "    Set route = New Worker\n",
        "    Call route.ConcreteOnly()\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("irouter".to_string(), interface),
        ("worker".to_string(), worker),
    ];
    let error = Vm::new().run_sub_multi(&modules, "Main").unwrap_err();
    assert!(error.contains("Interface 'irouter' has no"), "{error}");
}

#[test]
fn interface_variable_rejects_a_non_implementing_class_assignment() {
    let interface = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"IRouter\"\n",
        "Public Sub Run()\n",
        "End Sub\n",
    ))
    .unwrap();
    let stranger = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Stranger\"\n",
        "Public Sub Run()\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim route As IRouter\n",
        "    Set route = New Stranger\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("irouter".to_string(), interface),
        ("stranger".to_string(), stranger),
    ];
    let error = Vm::new().run_sub_multi(&modules, "Main").unwrap_err();
    assert_eq!(error, "Object variable 'route' requires 'irouter'");
}

#[test]
fn private_class_members_are_rejected_from_standard_modules() {
    let class = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Secret\"\n",
        "Private value As Long\n",
        "Private Sub Hidden()\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(concat!(
        "Sub Main()\n",
        "    Set secret = New Secret\n",
        "    Call secret.Hidden()\n",
        "End Sub\n",
    ))
    .unwrap();
    let modules = vec![("main".to_string(), main), ("secret".to_string(), class)];
    let error = Vm::new().run_sub_multi(&modules, "Main").unwrap_err();
    assert!(error.contains("Private"), "{error}");
}

#[test]
fn object_array_accepts_builtin_object_references() {
    let program = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim objects(0 To 1) As Object\n",
        "    Set cell = Range(\"A1\")\n",
        "    Set objects(0) = cell\n",
        "    Set fetched = objects(0)\n",
        "    fetched.Value = 17\n",
        "    result = Cells(1, 1).Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["result"], Variant::Integer(17));
}

#[test]
fn object_array_exposes_bounds_and_array_identity() {
    let program = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim objects(2 To 4, -1 To 1) As Object\n",
        "    lower1 = LBound(objects, 1)\n",
        "    upper1 = UBound(objects, 1)\n",
        "    lower2 = LBound(objects, 2)\n",
        "    upper2 = UBound(objects, 2)\n",
        "    arrayFlag = IsArray(objects)\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["lower1"], Variant::Integer(2));
    assert_eq!(vm.variables["upper1"], Variant::Integer(4));
    assert_eq!(vm.variables["lower2"], Variant::Integer(-1));
    assert_eq!(vm.variables["upper2"], Variant::Integer(1));
    assert_eq!(vm.variables["arrayflag"], Variant::Boolean(true));
}

#[test]
fn uninitialized_object_array_items_are_nothing_until_member_access() {
    let program = parser::parse(concat!(
        "Sub Main()\n",
        "    Dim objects(1 To 2) As Object\n",
        "    Set item = objects(1)\n",
        "    before = (item Is Nothing)\n",
        "    Set cell = Range(\"A1\")\n",
        "    Set objects(1) = cell\n",
        "    ReDim Preserve objects(1 To 3)\n",
        "    Set spare = objects(3)\n",
        "    after = (spare Is Nothing)\n",
        "    Set fetched = objects(1)\n",
        "    fetched.Value = 23\n",
        "    result = Cells(1, 1).Value\n",
        "End Sub\n",
    ))
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.variables["before"], Variant::Boolean(true));
    assert_eq!(vm.variables["after"], Variant::Boolean(true));
    assert_eq!(vm.variables["result"], Variant::Integer(23));
}

#[test]
fn implements_rejects_a_missing_member() {
    let interface = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"IWorker\"\n",
        "Public Sub Run(ByVal value As Long)\n",
        "End Sub\n",
    ))
    .unwrap();
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Implements IWorker\n",
    ))
    .unwrap();
    let main = parser::parse("Sub Main()\nEnd Sub\n").unwrap();
    let modules = vec![
        ("main".to_string(), main),
        ("iworker".to_string(), interface),
        ("worker".to_string(), worker),
    ];
    let error = Vm::new().run_sub_multi(&modules, "Main").unwrap_err();
    assert!(
        error.contains("does not implement Sub 'iworker.run'"),
        "{error}"
    );
}

/// Spill shapes for dynamic-array functions over a 2-D source. A wrong
/// shape silently writes values into the wrong cells (the generic
/// fallback is a single row), so every reshaping function is pinned
/// against the rectangle Excel produces.
#[test]
fn spill_shapes_match_excel_for_two_dimensional_sources() {
    let grid = [
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("x".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("y".into())),
        ((3, 1), Variant::Integer(1)),
        ((3, 2), Variant::Str("x".into())),
    ];
    let cases: &[(&str, (usize, usize))] = &[
        ("=UNIQUE(A1:B3)", (2, 2)),
        ("=UNIQUE(A1:B3,FALSE,TRUE)", (1, 2)),
        ("=UNIQUE(A1:A3)", (2, 1)),
        ("=SORT(A1:B3)", (3, 2)),
        ("=SORTBY(A1:B3,A1:A3)", (3, 2)),
        ("=TAKE(A1:B3,2)", (2, 2)),
        ("=TAKE(A1:B3,-2,1)", (2, 1)),
        ("=DROP(A1:B3,1)", (2, 2)),
        ("=DROP(A1:B3,1,1)", (2, 1)),
        ("=CHOOSECOLS(A1:B3,2)", (3, 1)),
        ("=CHOOSEROWS(A1:B3,1,3)", (2, 2)),
        ("=TRANSPOSE(A1:B3)", (2, 3)),
        ("=FILTER(A1:B3,A1:A3=1)", (2, 2)),
        ("=VSTACK(A1:B1,A3:B3)", (2, 2)),
        ("=HSTACK(A1:A3,B1:B3)", (3, 2)),
        ("=TOCOL(A1:B3)", (6, 1)),
        ("=TOROW(A1:B3)", (1, 6)),
        ("=WRAPROWS(SEQUENCE(5),2,0)", (3, 2)),
        ("=INDEX(A1:B3,0,2)", (3, 1)),
        ("=INDEX(A1:B3,2,0)", (1, 2)),
        ("=SEQUENCE(4)", (4, 1)),
    ];
    let mut failures = Vec::new();
    for (formula, (rows, cols)) in cases {
        let mut vm = Vm::new();
        for ((row, col), value) in &grid {
            vm.cells_mut().insert(
                (*row, *col),
                CellContent {
                    formula: None,
                    value: value.clone(),
                },
            );
        }
        if let Err(error) = vm
            .set_cell_formula(1, 4, formula)
            .and_then(|_| vm.recalculate_all_with_spills())
        {
            failures.push(format!("{formula}: {error}"));
            continue;
        }
        let shape = vm
            .xl
            .spill_rects
            .get("sheet1")
            .and_then(|anchors| anchors.get(&(1, 4)))
            .map(|rect| (rect.shape.rows, rect.shape.cols));
        if shape != Some((*rows, *cols)) {
            failures.push(format!("{formula}: expected {rows}x{cols}, got {shape:?}"));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn two_dimensional_unique_spills_rows_in_first_seen_order() {
    let mut vm = Vm::new();
    for ((row, col), value) in [
        ((1, 1), Variant::Integer(1)),
        ((1, 2), Variant::Str("x".into())),
        ((2, 1), Variant::Integer(2)),
        ((2, 2), Variant::Str("y".into())),
        ((3, 1), Variant::Integer(1)),
        ((3, 2), Variant::Str("x".into())),
    ] {
        vm.cells_mut().insert(
            (row, col),
            CellContent {
                formula: None,
                value,
            },
        );
    }
    vm.set_cell_formula(1, 4, "=UNIQUE(A1:B3)").unwrap();
    vm.recalculate_all_with_spills().unwrap();
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 5), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(2, 4), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 5), Variant::Str("y".into()));
    assert_eq!(vm.get_cell(3, 4), Variant::Empty);
}

fn run_mysub(src: &str) -> Vm {
    let prog = parser::parse(src).expect("parse");
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").expect("run");
    vm
}

#[test]
fn omitted_optional_without_default_binds_the_type_zero_value() {
    // `Optional x As T` with no `= default` is legal VBA: an omitted
    // argument is Missing (Variant) or T's zero value, never an error.
    let vm = run_mysub(
        "Sub Probe(row As Long, Optional extra As Variant, Optional n As Long, Optional s As String, Optional b As Boolean)\n\
                 Cells(row, 1).Value = IsMissing(extra)\n\
                 Cells(row, 2).Value = n + 1\n\
                 Cells(row, 3).Value = s & \"|\"\n\
                 Cells(row, 4).Value = b\n\
             End Sub\n\
             Sub mysub()\n\
                 Call Probe(1)\n\
                 Call Probe(2, 5, 9, \"x\", True)\n\
                 Call Probe(3, n:=4)\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 3), Variant::Str("|".into()));
    assert_eq!(vm.get_cell(1, 4), Variant::Boolean(false));
    assert_eq!(vm.get_cell(2, 1), Variant::Boolean(false));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 3), Variant::Str("x|".into()));
    assert_eq!(vm.get_cell(2, 4), Variant::Boolean(true));
    assert_eq!(vm.get_cell(3, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(5));
}

#[test]
fn omitted_optional_without_default_works_for_functions_and_object_params() {
    let vm = run_mysub(
        "Function Pick(Optional fallback As Variant) As Variant\n\
                 If IsMissing(fallback) Then\n\
                     Pick = \"none\"\n\
                 Else\n\
                     Pick = fallback\n\
                 End If\n\
             End Function\n\
             Function Size(Optional c As Collection) As Long\n\
                 If c Is Nothing Then\n\
                     Size = -1\n\
                 Else\n\
                     Size = c.Count\n\
                 End If\n\
             End Function\n\
             Sub mysub()\n\
                 Dim items As New Collection\n\
                 items.Add 1\n\
                 items.Add 2\n\
                 Cells(1, 1).Value = Pick()\n\
                 Cells(1, 2).Value = Pick(3)\n\
                 Cells(1, 3).Value = Size()\n\
                 Cells(1, 4).Value = Size(items)\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Str("none".into()));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(3));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(-1));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(2));
}

#[test]
fn for_each_iterates_variant_arrays_and_param_arrays() {
    let vm = run_mysub(
        "Sub AddAll(col As Long, ParamArray items() As Variant)\n\
                 Dim v As Variant, total As Long\n\
                 total = 0\n\
                 For Each v In items\n\
                     total = total + v\n\
                 Next v\n\
                 Cells(1, col).Value = total\n\
             End Sub\n\
             Sub mysub()\n\
                 Dim parts As Variant, part As Variant, joined As String, count As Long\n\
                 Call AddAll(1, 1, 2, 3)\n\
                 Call AddAll(2)\n\
                 parts = Split(\"a,b,c\", \",\")\n\
                 For Each part In parts\n\
                     joined = joined & part\n\
                 Next part\n\
                 Cells(2, 1).Value = joined\n\
                 parts = Array(5, 6, 7, 8)\n\
                 For Each part In parts\n\
                     count = count + 1\n\
                     If part = 6 Then Exit For\n\
                 Next part\n\
                 Cells(2, 2).Value = count\n\
                 parts = Array()\n\
                 count = 0\n\
                 For Each part In parts\n\
                     count = count + 1\n\
                 Next part\n\
                 Cells(2, 3).Value = count\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(6));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(0));
    assert_eq!(vm.get_cell(2, 1), Variant::Str("abc".into()));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(2, 3), Variant::Integer(0));
}

#[test]
fn for_each_walks_a_two_dimensional_array_first_subscript_fastest() {
    let vm = run_mysub(
        "Sub mysub()\n\
                 Dim grid(1 To 2, 1 To 3) As Variant, r As Long, c As Long\n\
                 Dim cell As Variant, order As String\n\
                 For r = 1 To 2\n\
                     For c = 1 To 3\n\
                         grid(r, c) = r & c\n\
                     Next c\n\
                 Next r\n\
                 For Each cell In grid\n\
                     order = order & cell & \" \"\n\
                 Next cell\n\
                 Cells(1, 1).Value = order\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Str("11 21 12 22 13 23 ".into()));
}

#[test]
fn param_array_and_omitted_optional_bind_next_to_object_params() {
    let vm = run_mysub(
        "Sub Fill(c As Collection, Optional tag As Variant, ParamArray rest() As Variant)\n\
                 Dim v As Variant\n\
                 If IsMissing(tag) Then c.Add \"untagged\" Else c.Add tag\n\
                 For Each v In rest\n\
                     c.Add v\n\
                 Next v\n\
             End Sub\n\
             Sub mysub()\n\
                 Dim items As New Collection\n\
                 Call Fill(items)\n\
                 Call Fill(items, \"t\", 1, 2)\n\
                 Cells(1, 1).Value = items.Count\n\
                 Cells(1, 2).Value = items(1)\n\
                 Cells(1, 3).Value = items(2)\n\
                 Cells(1, 4).Value = items(4)\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 2), Variant::Str("untagged".into()));
    assert_eq!(vm.get_cell(1, 3), Variant::Str("t".into()));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(2));
}

#[test]
fn procedure_locals_are_scoped_to_each_call() {
    let vm = run_mysub(
        "Sub Acc(n As Long)\n\
                 Dim s As Long\n\
                 s = s + n\n\
                 leaked = 7\n\
                 Cells(1, n).Value = s\n\
             End Sub\n\
             Sub Inner()\n\
                 Dim i As Long\n\
                 For i = 1 To 10\n\
                 Next i\n\
             End Sub\n\
             Sub mysub()\n\
                 Dim i As Long, n As Long, secret As Long\n\
                 secret = 42\n\
                 Call Acc(1)\n\
                 Call Acc(2)\n\
                 For i = 1 To 3\n\
                     n = n + 1\n\
                     Call Inner\n\
                 Next i\n\
                 Cells(3, 2).Value = n\n\
                 Cells(3, 3).Value = i\n\
             End Sub\n",
    );
    // `Dim s` starts at zero on every call instead of carrying 1 over.
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    // The callee's own loop counter does not clobber the caller's.
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(3));
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(4));
    assert!(!vm.variables.contains_key("leaked"));
    assert_eq!(vm.variables["secret"], Variant::Integer(42));
    // Neither side can read the other's locals.
    for src in [
        "Sub Peek()\n    Cells(1, 1).Value = secret\nEnd Sub\nSub mysub()\n    secret = 42\n    Call Peek\nEnd Sub\n",
        "Sub Hide()\n    leaked = 7\nEnd Sub\nSub mysub()\n    Call Hide\n    Cells(1, 1).Value = leaked\nEnd Sub\n",
    ] {
        let prog = parser::parse(src).unwrap();
        let mut vm = Vm::new();
        let error = vm.run_sub(&prog, "mysub").unwrap_err();
        assert!(error.contains("Undefined variable"), "{error}");
    }
}

#[test]
fn recursive_calls_keep_a_separate_local_frame_per_activation() {
    let vm = run_mysub(
        "Function Fact(n As Long) As Long\n\
                 Dim below As Long\n\
                 If n <= 1 Then\n\
                     Fact = 1\n\
                 Else\n\
                     below = Fact(n - 1)\n\
                     Fact = n * below\n\
                 End If\n\
             End Function\n\
             Sub Walk(depth As Long)\n\
                 Dim mine As Long\n\
                 mine = depth * 10\n\
                 If depth < 3 Then Call Walk(depth + 1)\n\
                 Cells(depth, 2).Value = mine\n\
             End Sub\n\
             Sub mysub()\n\
                 Cells(1, 1).Value = Fact(6)\n\
                 Call Walk(1)\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(720));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(20));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(30));
}

#[test]
fn byref_arguments_still_reach_the_callers_locals_through_two_levels() {
    let vm = run_mysub(
        "Sub Bump(ByRef v As Long)\n\
                 v = v + 1\n\
                 Cells(1, 2).Value = v\n\
             End Sub\n\
             Sub Twice(ByRef v As Long)\n\
                 Call Bump(v)\n\
                 Call Bump(v)\n\
             End Sub\n\
             Sub Fill(c As Collection)\n\
                 Dim local As New Collection\n\
                 c.Add \"x\"\n\
                 Set c = local\n\
             End Sub\n\
             Sub mysub()\n\
                 Dim total As Long, items As Collection, original As Collection\n\
                 total = 5\n\
                 Call Twice(total)\n\
                 Cells(1, 1).Value = total\n\
                 Set items = New Collection\n\
                 Set original = items\n\
                 Call Fill(items)\n\
                 Cells(1, 3).Value = original.Count\n\
                 Cells(1, 4).Value = items.Count\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(7));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(0));
}

#[test]
fn caller_objects_survive_collection_in_a_callee_that_allocates() {
    // The callee allocates enough objects to trigger reclamation while
    // the caller's only reference to its Collection is parked in a
    // suspended frame.
    let vm = run_mysub(
        "Sub Churn()\n\
                 Dim i As Long, tmp As Collection\n\
                 For i = 1 To 100\n\
                     Set tmp = New Collection\n\
                     tmp.Add i\n\
                 Next i\n\
             End Sub\n\
             Sub mysub()\n\
                 Dim keep As New Collection\n\
                 keep.Add \"kept\"\n\
                 Call Churn\n\
                 Cells(1, 1).Value = keep.Count\n\
                 Cells(1, 2).Value = keep(1)\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(1, 2), Variant::Str("kept".into()));
}

#[test]
fn module_variables_are_shared_and_public_ones_cross_modules() {
    let helper = parser::parse(
        "Attribute VB_Name = \"Helper\"\n\
             Public counter As Long\n\
             Public shared As Collection\n\
             Private hidden As Long\n\
             Sub Tick()\n\
                 counter = counter + 1\n\
                 hidden = hidden + 1\n\
                 shared.Add counter\n\
             End Sub\n",
    )
    .unwrap();
    let main = parser::parse(
        "Attribute VB_Name = \"Main\"\n\
             Sub Run(d As Scripting.Dictionary)\n\
                 d.Add \"k\", 1\n\
             End Sub\n\
             Sub Main()\n\
                 Dim d As New Scripting.Dictionary\n\
                 Set shared = New Collection\n\
                 Call Tick\n\
                 Call Tick\n\
                 Call Run(d)\n\
                 Cells(1, 1).Value = counter\n\
                 Cells(1, 2).Value = shared.Count\n\
                 Cells(1, 4).Value = d.Count\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[("Main".to_string(), main), ("Helper".to_string(), helper)],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(1));
    assert!(
        vm.vba
            .module_variables
            .contains_key(&(Some("helper".to_string()), "hidden".to_string()))
    );
}

#[test]
fn for_counter_ends_one_step_past_and_honours_body_assignments() {
    let vm = run_mysub(
        "Sub mysub()\n\
                 Dim i As Long, n As Long\n\
                 For i = 1 To 3\n\
                 Next i\n\
                 Cells(1, 1).Value = i\n\
                 For i = 10 To 1 Step -4\n\
                 Next i\n\
                 Cells(1, 2).Value = i\n\
                 For i = 5 To 1\n\
                 Next i\n\
                 Cells(1, 3).Value = i\n\
                 For i = 1 To 10\n\
                     n = n + 1\n\
                     i = i + 1\n\
                 Next i\n\
                 Cells(1, 4).Value = n\n\
                 For i = 1 To 10\n\
                     If i = 4 Then Exit For\n\
                 Next i\n\
                 Cells(1, 5).Value = i\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(4));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(-2));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(5));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(5));
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(4));
}

#[test]
fn named_module_private_state_is_visible_from_every_procedure() {
    // `Attribute VB_Name` keeps its source casing on each procedure;
    // module-level lookups must still find the lowercase-keyed state.
    let vm = run_mysub(
        "Attribute VB_Name = \"MixedCase\"\n\
             Private items As Collection\n\
             Private Const BASE As Long = 100\n\
             Private total As Long\n\
             Sub AddOne()\n\
                 Dim alias As Collection\n\
                 Set alias = items\n\
                 alias.Add BASE\n\
                 total = total + BASE\n\
             End Sub\n\
             Sub mysub()\n\
                 Set items = New Collection\n\
                 Call AddOne\n\
                 Call AddOne\n\
                 Cells(1, 1).Value = items.Count\n\
                 Cells(1, 2).Value = total\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(200));
}

#[test]
fn bare_procedure_calls_without_call_run_the_procedure() {
    let vm = run_mysub(
        "Sub Fill(row As Long, Optional text As String = \"d\", Optional n As Long = 1)\n\
                 Cells(row, 1).Value = text\n\
                 Cells(row, 2).Value = n\n\
             End Sub\n\
             Function Bump(ByRef v As Long) As Long\n\
                 v = v + 1\n\
                 Bump = v\n\
             End Function\n\
             Sub Ping()\n\
                 Cells(9, 9).Value = \"pinged\"\n\
             End Sub\n\
             Sub mysub()\n\
                 Dim counter As Long\n\
                 Ping\n\
                 Fill 1\n\
                 Fill 2, \"x\", 5\n\
                 Fill 3, , 7\n\
                 Fill row:=4, n:=8\n\
                 Bump counter\n\
                 If counter = 1 Then Fill 5, \"if\"\n\
                 Beep\n\
                 Cells(6, 1).Value = counter\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(9, 9), Variant::Str("pinged".into()));
    assert_eq!(vm.get_cell(1, 1), Variant::Str("d".into()));
    assert_eq!(vm.get_cell(2, 1), Variant::Str("x".into()));
    assert_eq!(vm.get_cell(2, 2), Variant::Integer(5));
    assert_eq!(vm.get_cell(3, 1), Variant::Str("d".into()));
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(7));
    assert_eq!(vm.get_cell(4, 2), Variant::Integer(8));
    assert_eq!(vm.get_cell(5, 1), Variant::Str("if".into()));
    // `Bump counter` passes ByRef, as a bare call does in VBA.
    assert_eq!(vm.get_cell(6, 1), Variant::Integer(1));
}

#[test]
fn bare_calls_reach_class_methods_and_other_modules() {
    let helper = parser::parse(
        "Attribute VB_Name = \"Helper\"\n\
             Sub Mark(col As Long)\n\
                 Cells(1, col).Value = \"helper\"\n\
             End Sub\n",
    )
    .unwrap();
    let worker = parser::parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Worker\"\n",
        "Public Sub Run()\n",
        "    Step 2\n",
        "End Sub\n",
        "Private Sub Step(col As Long)\n",
        "    Cells(1, col).Value = \"class\"\n",
        "End Sub\n",
    ))
    .unwrap();
    let main = parser::parse(
        "Attribute VB_Name = \"Main\"\n\
             Sub Main()\n\
                 Dim w As New Worker\n\
                 Mark 1\n\
                 w.Run\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub_multi(
        &[
            ("Main".to_string(), main),
            ("Helper".to_string(), helper),
            ("Worker".to_string(), worker),
        ],
        "Main.Main",
    )
    .unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Str("helper".into()));
    assert_eq!(vm.get_cell(1, 2), Variant::Str("class".into()));
}

#[test]
fn unknown_bare_statements_are_still_skipped_and_external_effects_blocked() {
    let prog = parser::parse("Sub mysub()\n    DoEvents\n    Shell \"calc\"\nEnd Sub\n").unwrap();
    let mut vm = Vm::new();
    vm.reject_blocked_external_effects = false;
    vm.run_sub(&prog, "mysub").unwrap();
    let mut vm = Vm::new();
    let error = vm.run_sub(&prog, "mysub").unwrap_err();
    assert!(error.starts_with("SECURITY:"), "{error}");
}

#[test]
fn positional_omitted_arguments_bind_optional_defaults() {
    let vm = run_mysub(
        "Function Join3(Optional a As String = \"A\", Optional b As String = \"B\", Optional c As String = \"C\") As String\n\
                 Join3 = a & b & c & IsMissing(b)\n\
             End Function\n\
             Sub mysub()\n\
                 Cells(1, 1).Value = Join3(\"x\", , \"z\")\n\
                 Cells(1, 2).Value = Join3(, \"y\")\n\
                 Cells(1, 3).Value = Join3(\"x\", )\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Str("xBzTrue".into()));
    assert_eq!(vm.get_cell(1, 2), Variant::Str("AyCFalse".into()));
    assert_eq!(vm.get_cell(1, 3), Variant::Str("xBCTrue".into()));
    let prog = parser::parse(
        "Sub Need(a As Long, b As Long)\nEnd Sub\nSub mysub()\n    Call Need(1, )\nEnd Sub\n",
    )
    .unwrap();
    let error = Vm::new().run_sub(&prog, "mysub").unwrap_err();
    assert!(error.contains("missing required argument 2"), "{error}");
}

#[test]
fn for_each_over_an_inline_array_expression() {
    let vm = run_mysub(
        "Sub mysub()\n\
                 Dim v As Variant, total As Long, joined As String, groups As Variant\n\
                 For Each v In Array(1, 2, 3)\n\
                     total = total + v\n\
                 Next v\n\
                 For Each v In Split(\"a-b-c\", \"-\")\n\
                     joined = joined & v\n\
                 Next\n\
                 groups = Array(Array(1, 2), Array(3))\n\
                 For Each v In groups(0)\n\
                     total = total + v\n\
                 Next v\n\
                 Cells(1, 1).Value = total\n\
                 Cells(1, 2).Value = joined\n\
             End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(9));
    assert_eq!(vm.get_cell(1, 2), Variant::Str("abc".into()));
    let prog = parser::parse("Sub mysub()\n    For Each v In 5\n    Next v\nEnd Sub\n").unwrap();
    let error = Vm::new().run_sub(&prog, "mysub").unwrap_err();
    assert!(error.contains("For Each"), "{error}");
}

#[test]
fn dictionary_remove_keeps_later_keys_findable() {
    let vm = run("Sub MySub()\n\
                Set d = New Scripting.Dictionary\n\
                d.Add \"a\", 1\n\
                d.Add \"b\", 2\n\
                d.Add \"c\", 3\n\
                d.Remove \"a\"\n\
                b = d(\"b\")\n\
                c = d(\"c\")\n\
                d(\"c\") = 30\n\
                c2 = d(\"c\")\n\
                gone = d.Exists(\"a\")\n\
            End Sub\n");
    assert_eq!(vm.variables["b"], Variant::Integer(2));
    assert_eq!(vm.variables["c"], Variant::Integer(3));
    assert_eq!(vm.variables["c2"], Variant::Integer(30));
    assert_eq!(vm.variables["gone"], Variant::Boolean(false));
}

#[test]
fn end_queries_skip_empty_cells_and_far_apart_rows() {
    let mut vm = Vm::new();
    let cells = vm.cells_mut();
    for (position, value) in [
        ((3, 2), Variant::Integer(1)),
        ((700, 2), Variant::Integer(2)),
        ((900, 2), Variant::Empty),
        ((5000, 1), Variant::Integer(3)),
        ((7, 9), Variant::Empty),
    ] {
        cells.insert(
            position,
            CellContent {
                formula: None,
                value,
            },
        );
    }
    assert_eq!(vm.last_nonempty_row(2, 1_048_576), 700);
    assert_eq!(vm.last_nonempty_row(2, 699), 3);
    assert_eq!(vm.last_nonempty_row(2, 2), 1);
    assert_eq!(vm.last_nonempty_row(4, 1_048_576), 1);
    assert_eq!(vm.last_nonempty_col(3, 16_384), 2);
    assert_eq!(vm.last_nonempty_col(7, 16_384), 1);
}

#[test]
fn collection_keys_stay_correct_after_inserts_and_removes() {
    let vm = run("Sub MySub()\n\
                Dim c As New Collection\n\
                c.Add 1, \"a\"\n\
                c.Add 2, \"b\"\n\
                c.Add 3, \"c\", \"a\"\n\
                c.Remove \"a\"\n\
                x = c(\"C\")\n\
                y = c(\"b\")\n\
                first = c(1)\n\
                c.Add 4, \"a\"\n\
                z = c(\"a\")\n\
            End Sub\n");
    assert_eq!(vm.variables["x"], Variant::Integer(3));
    assert_eq!(vm.variables["y"], Variant::Integer(2));
    assert_eq!(vm.variables["first"], Variant::Integer(3));
    assert_eq!(vm.variables["z"], Variant::Integer(4));
}

/// Found with `formal/tla/Recalc.tla`: a canceled recalculation forgot the
/// sheets it had not reached, so a later read saw their old results.
#[test]
fn a_canceled_recalculation_is_finished_by_the_next_read() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet2");
    for sheet in ["sheet1", "sheet2"] {
        vm.set_active_sheet(sheet).unwrap();
        vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
        vm.set_cell_formula(1, 2, "=A1*2").unwrap();
    }
    vm.refresh_formulas_for_read().unwrap();
    for sheet in ["sheet1", "sheet2"] {
        vm.set_active_sheet(sheet).unwrap();
        vm.set_cell_value(1, 1, Variant::Integer(5)).unwrap();
    }
    let flag = Arc::new(std::sync::atomic::AtomicBool::new(true));
    vm.set_cancellation(Some(flag.clone()));
    let error = vm.refresh_formulas_for_read().unwrap_err();
    assert!(error.starts_with("CANCELED"), "{error}");
    flag.store(false, std::sync::atomic::Ordering::Relaxed);
    vm.refresh_formulas_for_read().unwrap();
    for sheet in ["sheet1", "sheet2"] {
        vm.set_active_sheet(sheet).unwrap();
        assert_eq!(vm.get_cell(1, 2).to_string(), "10", "{sheet}");
    }
}

#[test]
fn row_delete_and_insert_loops_keep_formulas_pointing_at_their_cells() {
    let vm = run(r#"
Sub mysub()
    Dim i As Long
    For i = 1 To 6
        Cells(i, 1).Value = i
    Next i
    Rows(2).Delete
    Range("B1").Formula = "=A5"
    Rows(2).Delete
    Rows(1).Insert
    Calculate
End Sub
"#);
    assert_eq!(
        vm.get_cell(2, 2),
        Variant::Integer(6),
        "the formula moved down with its row and follows the cell holding 6"
    );
}

#[test]
fn worksheet_functions_read_the_range_itself() {
    let vm = run(r#"
Sub mysub()
    Range("A1").Value = "a"
    Range("A2").Value = "b"
    Range("A3").Value = "a"
    Range("B1").Value = 1
    Range("B2").Value = 2
    Range("B3").Value = 3
    Range("D1").Value = WorksheetFunction.SumIf(Range("A1:A3"), "a", Range("B1:B3"))
    Range("D2").Value = WorksheetFunction.SumIf(Range("A1:A3"), "a", Range("B1"))
    Range("D3").Value = WorksheetFunction.SumIf(Range("B1:B3"), ">1")
    Range("D4").Value = WorksheetFunction.CountA(Range("A1:B4"))
    Range("D5").Value = WorksheetFunction.Count(Range("A1:B4"))
End Sub
"#);
    let got: Vec<Variant> = (1..=5).map(|row| vm.get_cell(row, 4)).collect();
    assert_eq!(
        got,
        [4, 4, 5, 6, 3].map(Variant::Integer),
        "SumIf sizes a short sum range from its first cell, as Excel does"
    );
}

#[test]
fn clearing_a_large_range_recalculates_the_formulas_that_read_it() {
    let vm = run(r#"
Sub mysub()
    Range("A1:J500").Value = 1
    Range("L1").Formula = "=SUM(A1:J500)"
    Application.Calculate
    Range("A1:J499").ClearContents
    Application.Calculate
End Sub
"#);
    assert_eq!(vm.get_cell(1, 12), Variant::Integer(10));
}

#[test]
fn formulas_sharing_a_large_formula_range_are_ordered_after_all_of_it() {
    let parse = |text: &str| crate::formula::parse(text).unwrap();
    // 30 readers of A1:A40 come first in the list; the range's own formulas
    // follow, and one formula inside its own range still sorts.
    let mut cells: Vec<(u32, u32, crate::formula::FormulaExpr)> = (1..=30)
        .map(|row| (row, 2, parse("=SUM(A1:A40)")))
        .collect();
    cells.extend((1..=40).map(|row| (row, 1, parse("=1+1"))));
    cells.push((50, 1, parse("=SUM(A1:A50)")));
    let order = topo_sort_formulas(&cells, None).unwrap();
    assert_eq!(order.len(), cells.len());
    let at = |index: usize| order.iter().position(|&i| i == index).unwrap();
    for reader in (0..30).chain([70]) {
        assert!((30..70).all(|source| at(source) < at(reader)));
    }
}
