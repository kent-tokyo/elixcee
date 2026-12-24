//! Formulas that share a range are answered from an index during a
//! recalculation. A formula written on its own is evaluated without it, so
//! the two must agree.

use elixcee::parser::parse;
use elixcee::vm::{Variant, Vm};

const ROWS: u32 = 120;

fn data() -> Vm {
    let mut vm = Vm::new();
    for row in 1..=ROWS {
        let key = match row % 7 {
            0 => Variant::Str("Apple".into()),
            1 => Variant::Str("apple".into()),
            2 => Variant::Str("5".into()),
            3 => Variant::Integer(5),
            4 => Variant::Float(5.0),
            5 => Variant::Boolean(true),
            _ => Variant::Empty,
        };
        vm.set_cell_value(row, 1, key).unwrap();
        vm.set_cell_value(row, 2, Variant::Integer(i64::from(row % 11)))
            .unwrap();
        // A formula column the shared ranges include.
        vm.set_cell_formula(row, 3, &format!("=B{row}*2")).unwrap();
    }
    vm
}

#[test]
fn shared_ranges_give_the_same_results_as_single_formulas() {
    let a = format!("$A$1:$A${ROWS}");
    let b = format!("$B$1:$B${ROWS}");
    let c = format!("$C$1:$C${ROWS}");
    let mut formulas = Vec::new();
    for criteria in [
        "\"apple\"",
        "\"5\"",
        "5",
        "\"TRUE\"",
        "\"\"",
        "\">3\"",
        "\"a*\"",
        "A1",
        "A7",
        "\"zz\"",
    ] {
        formulas.push(format!("=COUNTIF({a},{criteria})"));
        formulas.push(format!("=SUMIF({a},{criteria},{c})"));
        formulas.push(format!("=COUNTIFS({a},{criteria},{b},4)"));
        formulas.push(format!("=SUMIFS({c},{b},4,{a},{criteria})"));
        formulas.push(format!("=IFERROR(AVERAGEIF({a},{criteria},{c}),\"none\")"));
        formulas.push(format!("=IFERROR(MAXIFS({c},{a},{criteria}),\"none\")"));
        formulas.push(format!("=IFERROR(MINIFS({c},{a},{criteria}),\"none\")"));
        formulas.push(format!(
            "=IFERROR(VLOOKUP({criteria},$A$1:$C${ROWS},3,FALSE),\"none\")"
        ));
        formulas.push(format!("=IFERROR(MATCH({criteria},{a},0),\"none\")"));
    }
    for k in [1, 2, 60, 120] {
        formulas.push(format!("=LARGE({c},{k})"));
        formulas.push(format!("=SMALL({c},{k})"));
        formulas.push(format!("=RANK(C{k},{c})"));
        formulas.push(format!("=RANK(C{k},{c},1)"));
    }
    // A number the range doesn't hold has no rank.
    formulas.push(format!("=IFERROR(RANK(999,{c}),\"none\")"));
    for name in ["SUM", "AVERAGE", "MAX", "MIN", "COUNT", "COUNTA", "MEDIAN"] {
        formulas.push(format!("={name}({c})"));
    }

    let mut shared = data();
    // Each formula three times, so later ones are answered from the cache.
    for (row, formula) in (1..).zip(&formulas) {
        for col in 5..=7 {
            shared.set_cell_formula(row, col, formula).unwrap();
        }
    }
    // Change the data so the recalculation has to do the work again.
    shared.set_cell_value(3, 2, Variant::Integer(4)).unwrap();
    shared.recalculate_all().unwrap();

    let mut single = data();
    single.set_cell_value(3, 2, Variant::Integer(4)).unwrap();
    single.recalculate_all().unwrap();
    for (index, formula) in formulas.iter().enumerate() {
        single.set_cell_formula(1, 9, formula).unwrap();
        let expected = single.get_cell(1, 9);
        for col in 5..=7 {
            assert_eq!(
                shared.get_cell(index as u32 + 1, col),
                expected,
                "{formula}"
            );
        }
    }
}

#[test]
fn a_macro_reads_each_formula_it_has_just_written() {
    let mut vm = Vm::new();
    let program = parse(
        "Sub Main()\n\
         Dim i As Long\n\
         For i = 1 To 200\n\
         Cells(i, 1).Value = i\n\
         Cells(i, 2).Formula = \"=A\" & i & \"*2\"\n\
         Cells(i, 3).Formula = \"=SUM($B$1:B\" & i & \")\"\n\
         Cells(i, 4).Value = Cells(i, 3).Value\n\
         Next i\n\
         Cells(1, 1).Value = 100\n\
         Cells(1, 5).Value = Cells(200, 3).Value\n\
         End Sub\n",
    )
    .unwrap();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(200, 4), Variant::Integer(200 * 201));
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(200 * 201 + 198));
}

#[test]
fn a_byref_array_keeps_the_changes_made_by_the_callee() {
    let mut vm = Vm::new();
    let program = parse(
        "Sub Main()\n\
         Dim a(1 To 3) As Long\n\
         a(1) = 1\n\
         Bump a\n\
         Bump a\n\
         Cells(1, 1).Value = a(1)\n\
         Cells(1, 2).Value = Total(a)\n\
         Cells(1, 3).Value = a(3)\n\
         End Sub\n\
         Sub Bump(x() As Long)\n\
         x(1) = x(1) + 1\n\
         x(3) = x(3) + 5\n\
         End Sub\n\
         Function Total(x() As Long) As Long\n\
         Total = x(1) + x(2) + x(3)\n\
         End Function\n",
    )
    .unwrap();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(3));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(13));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(10));
}
