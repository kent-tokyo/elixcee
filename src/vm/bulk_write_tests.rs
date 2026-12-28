//! A large `write_rect` is not tracked cell by cell for the workbook-wide
//! incremental recalculation; the next recalculation rebuilds instead and
//! must still see every written value.

use super::*;

fn column_of_ones(rows: u32) -> Vec<Vec<Variant>> {
    (0..rows).map(|_| vec![Variant::Integer(1)]).collect()
}

#[test]
fn a_bulk_write_still_updates_formulas_on_other_sheets() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    vm.set_cell_formula(1, 1, "=SUM(Data!A1:A100000)").unwrap();
    vm.set_cell_formula(1, 2, "=Data!A70000*2").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(0));

    vm.write_rect("data", (1, 1), &column_of_ones(70_000));
    assert!(!vm.xl.workbook_formula_tracking_valid);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(70_000));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(2));

    // A small write after it is tracked again, cell by cell.
    vm.write_rect("data", (70_000, 1), &[vec![Variant::Integer(5)]]);
    assert!(vm.xl.workbook_formula_tracking_valid);
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(70_004));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(10));
}

/// Lookups reuse an index between calls, so every kind of write to the
/// looked-up range has to drop it.
#[test]
fn repeated_lookups_see_writes_made_between_them() {
    let code = "Sub Main()\n\
        Dim i As Long\n\
        For i = 1 To 200\n\
        Cells(i, 1).Value = i\n\
        Cells(i, 2).Value = i * 10\n\
        Next i\n\
        For i = 1 To 3\n\
        Cells(300, i).Value = Application.VLookup(150, Range(\"A1:B200\"), 2, False)\n\
        Next i\n\
        Cells(150, 2).Value = 7\n\
        Cells(301, 1).Value = Application.VLookup(150, Range(\"A1:B200\"), 2, False)\n\
        Cells(150, 1).Value = 999\n\
        Cells(302, 1).Value = IsError(Application.VLookup(150, Range(\"A1:B200\"), 2, False))\n\
        Rows(1).Delete\n\
        Cells(310, 1).Value = Application.Match(999, Range(\"A1:A200\"), 0)\n\
        Rows(1).Insert\n\
        Cells(304, 1).Value = Application.Match(999, Range(\"A1:A200\"), 0)\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(300, 1), Variant::Integer(1500));
    assert_eq!(vm.get_cell(301, 1), Variant::Integer(7));
    assert_eq!(vm.get_cell(302, 1), Variant::Boolean(true));
    assert_eq!(vm.get_cell(311, 1), Variant::Integer(149));
    assert_eq!(vm.get_cell(304, 1), Variant::Integer(150));
}

/// A range given to `WorksheetFunction` follows Excel: blank cells and text
/// are not numbers.
#[test]
fn worksheet_functions_over_a_range_skip_blanks_and_text() {
    let code = "Sub Main()\n\
        Range(\"A1\").Value = 4\n\
        Range(\"A2\").Value = 8\n\
        Range(\"A4\").Value = \"x\"\n\
        Cells(1, 3).Value = Application.WorksheetFunction.Average(Range(\"A1:A10\"))\n\
        Cells(2, 3).Value = Application.WorksheetFunction.Min(Range(\"A1:A10\"))\n\
        Cells(3, 3).Value = Application.WorksheetFunction.Sum(Range(\"A1:A10\"), 3)\n\
        Cells(4, 3).Value = Application.WorksheetFunction.CountIf(Range(\"A1:A10\"), \">5\")\n\
        Cells(5, 3).Value = Application.WorksheetFunction.CountIf(Range(\"A1:A10\"), \">5\")\n\
        Cells(5, 1).Value = 9\n\
        Cells(6, 3).Value = Application.WorksheetFunction.CountIf(Range(\"A1:A10\"), \">5\")\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    let results: Vec<Variant> = (1..=6).map(|row| vm.get_cell(row, 3)).collect();
    assert_eq!(results, [6, 4, 15, 1, 1, 2].map(Variant::Integer));
}

#[test]
fn a_formula_using_a_one_cell_name_yields_a_number() {
    let code = "Sub Main()\n\
        ActiveWorkbook.Names.Add Name:=\"Rate\", RefersTo:=\"=Sheet1!$H$1\"\n\
        Range(\"H1\").Value = 2\n\
        Range(\"A1\").Value = 5\n\
        Range(\"D1\").Formula = \"=A1*Rate\"\n\
        Range(\"E1\").Value = Range(\"D1\").Value + 1\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(1, 5), Variant::Integer(11));
}

/// Copying a whole row keeps only cells that hold something.
#[test]
fn copying_whole_rows_makes_no_blank_cells_and_clears_the_destination() {
    let code = "Sub Main()\n\
        Range(\"A1\").Value = 1\n\
        Range(\"C1\").Value = 3\n\
        Range(\"B5\").Value = \"old\"\n\
        Range(\"Z5\").Value = \"old\"\n\
        ActiveSheet.Rows(1).Copy ActiveSheet.Rows(5)\n\
        ActiveSheet.Columns(1).Copy ActiveSheet.Columns(8)\n\
        End Sub\n";
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    assert_eq!(vm.get_cell(5, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(5, 2), Variant::Empty);
    assert_eq!(vm.get_cell(5, 3), Variant::Integer(3));
    assert_eq!(vm.get_cell(5, 26), Variant::Empty);
    assert_eq!(vm.get_cell(5, 8), Variant::Integer(1));
    assert!(vm.cells().len() < 12, "{}", vm.cells().len());
}

/// A recalculation that reuses the kept workbook plan must give what one
/// that lays the workbook out afresh gives (a cloned `Vm` has no plan),
/// whatever was written in between.
#[test]
fn a_reused_workbook_plan_matches_a_fresh_one() {
    const SHEETS: [&str; 3] = ["sheet1", "data", "out"];
    const FORMULAS: [&str; 14] = [
        "=Data!A1*2",
        "=SUM(Data!A1:A8)",
        "=SUMIF(Data!A1:A8,\">3\",Data!B1:B8)",
        "=SUM(Data!A:A)+Sheet1!A2",
        "=Total+1",
        "=Out!C1+Data!C1",
        "=VLOOKUP(3,Data!A1:B8,2,FALSE)",
        "=FORMULATEXT(Data!C1)",
        "=ISFORMULA(Data!C2)&Data!C2",
        "=INDIRECT(\"Data!A\"&Sheet1!A1)",
        "=COUNTIF(Data!B:B,Sheet1!B1)",
        "=SUM(Data!C1:C8,Out!A1)",
        "=Out!A1+1",
        "=IF(Data!A1>2,SUM(Out!A1:C8),RAND()*0)",
    ];
    let mut state = 0x2545_f491_4f6c_dd1du64;
    let mut next = |limit: u32| {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        (state % u64::from(limit)) as u32
    };
    let mut reused = 0;
    for round in 0..120 {
        let mut vm = Vm::new();
        vm.ensure_sheet("Data");
        vm.ensure_sheet("Out");
        // Every other round starts with formulas on their own sheet only, so
        // that no workbook plan is needed until one reaches across.
        let local = round % 2 == 1;
        if !local {
            vm.named_ranges
                .insert("total".to_string(), "Data!A1:A4".to_string());
        }
        for _ in 0..80 {
            let sheet = SHEETS[next(3) as usize];
            let (row, col) = (next(8) + 1, next(3) + 1);
            match next(20) {
                0 | 1 => {
                    // Mostly past the cells other formulas read, where a new
                    // formula joins the kept plan.
                    let (row, col) = if next(3) == 0 {
                        (row, col)
                    } else {
                        (next(30) + 1, next(6) + 1)
                    };
                    let formula = if local && next(12) != 0 {
                        ["=A1*2", "=SUM(A1:A8)", "=B2+C3", "=SUM(A:A)"][next(4) as usize]
                    } else {
                        FORMULAS[next(14) as usize]
                    };
                    let previous = std::mem::replace(&mut vm.active_sheet, sheet.to_string());
                    vm.set_cell_formula(row, col, formula).unwrap();
                    vm.active_sheet = previous;
                }
                2 => {
                    if let Some(cells) = vm.xl.sheets.get_mut(sheet) {
                        cells.remove(&(row, col));
                    }
                    vm.xl.workbook_formula_tracking_valid = false;
                }
                3 if next(4) == 0 => {
                    let target = ["Data!A1:A4", "Data!B2:B6", "Out!A1"][next(3) as usize];
                    vm.named_ranges
                        .insert("total".to_string(), target.to_string());
                    vm.xl.workbook_formula_structure_dirty = true;
                }
                4 => {
                    if let Some(cell) = vm
                        .xl
                        .sheets
                        .get_mut(sheet)
                        .and_then(|cells| cells.get_mut(&(row, col)))
                    {
                        cell.value = Variant::Integer(99);
                        vm.xl.workbook_formula_tracking_valid = false;
                    }
                }
                _ => {
                    let value = Variant::Integer(i64::from(next(9)));
                    vm.set_cell_value_on_sheet(sheet, row, col, value).unwrap();
                }
            }
            if next(3) == 0 {
                continue;
            }
            let mut fresh = vm.clone();
            let expected = fresh.recalculate_all();
            reused += u32::from(vm.xl.workbook_plan.is_some());
            assert_eq!(vm.recalculate_all(), expected);
            for sheet in SHEETS {
                let values = |vm: &Vm| {
                    vm.xl.sheets.get(sheet).map(|cells| {
                        cells
                            .iter()
                            .map(|(&key, cell)| (key, cell.value.clone(), cell.formula.clone()))
                            .collect::<Vec<_>>()
                    })
                };
                assert_eq!(values(&vm), values(&fresh), "{sheet}");
            }
        }
    }
    assert!(reused > 500, "the plan was reused only {reused} times");
}

fn run_main(code: &str) -> Vm {
    let program = crate::parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "Main").unwrap();
    vm
}

/// A ByRef argument the callee can also reach by another name stays in step
/// with it during the call; one only it holds is written back on return.
#[test]
fn byref_arguments_stay_in_step_with_what_they_name() {
    let vm = run_main(
        "Dim m As Long\n\
         Sub Main()\n\
         Dim a As Long, v, s As Long\n\
         m = 1\n\
         Shared m\n\
         a = 1\n\
         Twice a, a\n\
         Cells(1, 2).Value = a\n\
         v = Range(\"D1:D2\").Value\n\
         Fill v\n\
         Cells(1, 3).Value = v(2, 1)\n\
         End Sub\n\
         Sub Shared(x As Long)\n\
         x = x + 1\n\
         Cells(1, 1).Value = m * 10 + x\n\
         End Sub\n\
         Sub Twice(x As Long, y As Long)\n\
         x = 5\n\
         y = y + 1\n\
         End Sub\n\
         Sub Fill(x)\n\
         x(2, 1) = 9\n\
         End Sub\n",
    );
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(22));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(6));
    assert_eq!(vm.get_cell(1, 3), Variant::Integer(9));
}

#[test]
fn a_module_level_string_grows_in_place_and_reads_back_whole() {
    let vm = run_main(
        "Dim s As String\n\
         Sub Main()\n\
         Dim i As Long, t As String\n\
         For i = 1 To 100\n\
         s = s & \"ab\"\n\
         t = s\n\
         s = s & Len(s)\n\
         Next i\n\
         Cells(1, 1).Value = Len(s)\n\
         Cells(1, 2).Value = Len(t)\n\
         End Sub\n",
    );
    // Each pass adds "ab" and then the length up to that point.
    let (mut s, mut t) = (String::new(), 0);
    for _ in 0..100 {
        s.push_str("ab");
        t = s.len();
        s.push_str(&t.to_string());
    }
    assert_eq!(vm.get_cell(1, 1), Variant::Integer(s.len() as i64));
    assert_eq!(vm.get_cell(1, 2), Variant::Integer(t as i64));
}

#[test]
fn a_whole_line_is_a_copy_destination() {
    let vm = run_main(
        "Sub Main()\n\
         Range(\"A1\").Value = 1\n\
         Range(\"B1\").Value = 2\n\
         Rows(1).Copy Rows(5)\n\
         Columns(1).Copy Destination:=Columns(4)\n\
         End Sub\n",
    );
    assert_eq!(vm.get_cell(5, 1), Variant::Integer(1));
    assert_eq!(vm.get_cell(5, 2), Variant::Integer(2));
    assert_eq!(vm.get_cell(1, 4), Variant::Integer(1));
    assert_eq!(vm.get_cell(5, 4), Variant::Integer(1));
}

#[test]
fn special_cells_groups_scattered_cells_into_areas() {
    let vm = run_main(
        "Sub Main()\n\
         Range(\"A1:B2\").Value = 1\n\
         Range(\"D2\").Value = 1\n\
         Range(\"A3\").Formula = \"=A1\"\n\
         Range(\"F1\").Value = Range(\"A1:D3\").SpecialCells(xlCellTypeConstants).Address\n\
         Range(\"F2\").Value = Range(\"A1:D3\").SpecialCells(xlCellTypeFormulas).Address\n\
         Range(\"F3\").Value = Range(\"A1:B2,B1:B3\").SpecialCells(xlCellTypeConstants).Count\n\
         End Sub\n",
    );
    let text = |row| vm.get_cell(row, 6);
    assert_eq!(text(1), Variant::Str("$A$1:$B$2,$D$2".into()));
    assert_eq!(text(2), Variant::Str("$A$3".into()));
    assert_eq!(text(3), Variant::Integer(4));
}

#[test]
fn formulatext_reads_a_formula_the_same_pass_evaluated() {
    let mut vm = Vm::new();
    vm.ensure_sheet("Data");
    vm.set_cell_formula(1, 1, "=Data!A1+1").unwrap();
    vm.set_cell_formula(2, 1, "=FORMULATEXT(A1)").unwrap();
    vm.recalculate_all().unwrap();
    assert_eq!(vm.get_cell(2, 1), Variant::Str("=Data!A1+1".into()));
}
