//! Multi-step business tasks, each ending with save, reload and a check of
//! the results. The steps are fixed: this tests the engine an AI tool would
//! drive, not a model.

use elixcee::analysis::{self, StructuralChange};
use elixcee::types::Variant;
use elixcee::vm::Vm;
use elixcee::{parser, save_workbook_verified};

fn workbook(sheets: &[&str]) -> Vm {
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.rename_sheet("sheet1", sheets[0]).unwrap();
    for name in &sheets[1..] {
        vm.ensure_sheet(name);
    }
    vm
}

/// Write rows from `A1` of `sheet`; text starting with `=` is a formula.
fn fill(vm: &mut Vm, sheet: &str, rows: &[&[&str]]) {
    vm.set_active_sheet(sheet).unwrap();
    for (r, row) in rows.iter().enumerate() {
        for (c, text) in row.iter().enumerate() {
            let (r, c) = (r as u32 + 1, c as u32 + 1);
            if text.is_empty() {
                continue;
            } else if text.starts_with('=') {
                vm.set_cell_formula(r, c, text).unwrap();
            } else {
                let value = match (text.parse::<i64>(), text.parse::<f64>()) {
                    (Ok(n), _) => Variant::Integer(n),
                    (_, Ok(f)) => Variant::Float(f),
                    _ => Variant::Str((*text).into()),
                };
                vm.set_cell_value(r, c, value).unwrap();
            }
        }
    }
}

/// Recalculate, save as `name`, read it back and check nothing was lost.
fn reopen(mut vm: Vm, name: &str) -> Vm {
    vm.recalculate_all_with_spills().unwrap();
    let dir = std::env::temp_dir().join(format!("elixcee-workflow-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join(name);
    let path = path.to_str().unwrap();
    save_workbook_verified(&vm, path).unwrap();
    let mut loaded = Vm::new();
    loaded.print_msgbox = false;
    loaded.load_workbook_file(path).unwrap();
    let diff = analysis::diff(&mut vm, &mut loaded);
    let lost: Vec<_> = diff
        .changes
        .iter()
        .filter(|c| {
            matches!(
                c.kind,
                "value" | "formula" | "type" | "number_format" | "merge"
            )
        })
        .collect();
    assert!(lost.is_empty(), "{name}: {lost:?}");
    assert!(analysis::audit(&loaded).findings.is_empty(), "{name}");
    loaded
}

#[track_caller]
fn number(vm: &Vm, sheet: &str, row: u32, col: u32) -> f64 {
    let key = vm.resolve_sheet_key(Some(sheet)).unwrap();
    match vm.get_sheet_cells(&key).and_then(|c| c.get(&(row, col))) {
        Some(cell) => match cell.value {
            Variant::Integer(n) => n as f64,
            Variant::Float(f) => f,
            ref other => panic!("{sheet} R{row}C{col}: {other:?}"),
        },
        None => panic!("{sheet} R{row}C{col} is empty"),
    }
}

#[test]
fn month_end_close() {
    let mut vm = workbook(&["East", "West", "Summary"]);
    for (sheet, sales) in [("East", ["100", "200"]), ("West", ["300", "400"])] {
        fill(
            &mut vm,
            sheet,
            &[
                &["item", "amount"],
                &["a", sales[0]],
                &["b", sales[1]],
                &["total", "=SUM(B2:B3)"],
            ],
        );
    }
    fill(
        &mut vm,
        "Summary",
        &[
            &["region", "amount"],
            &["East", "=East!B4"],
            &["West", "=West!B4"],
            &["all", "=SUM(B2:B3)"],
        ],
    );
    vm.set_number_format_on_sheet("summary", 2, 2, 4, 2, "#,##0");
    let vm = reopen(vm, "close.xlsx");
    assert_eq!(number(&vm, "Summary", 4, 2), 1000.0);
}

#[test]
fn sales_rows_added_inside_the_total() {
    let mut vm = workbook(&["Sales"]);
    fill(
        &mut vm,
        "Sales",
        &[
            &["item", "qty", "price", "amount"],
            &["a", "2", "10", "=B2*C2"],
            &["b", "3", "20", "=B3*C3"],
            &["total", "", "", "=SUM(D2:D3)"],
        ],
    );
    let below = StructuralChange::InsertRows { at: 4, count: 1 };
    assert!(
        !analysis::analyze_structural_edit(&vm, None, below)
            .unwrap()
            .is_safe()
    );
    let inside = StructuralChange::InsertRows { at: 3, count: 1 };
    assert!(
        analysis::analyze_structural_edit(&vm, None, inside)
            .unwrap()
            .is_safe()
    );
    inside.apply(&mut vm, "sales").unwrap();
    vm.set_cell_value(3, 1, Variant::Str("c".into())).unwrap();
    vm.set_cell_value(3, 2, Variant::Integer(1)).unwrap();
    vm.set_cell_value(3, 3, Variant::Integer(5)).unwrap();
    let suggestion = analysis::suggest(&vm, None, (3, 4)).unwrap().remove(0);
    assert_eq!(suggestion.formula, "=B3*C3");
    vm.set_cell_formula(3, 4, &suggestion.formula).unwrap();
    let vm = reopen(vm, "sales.xlsx");
    assert_eq!(number(&vm, "Sales", 5, 4), 85.0);
}

#[test]
fn inventory_lookups_and_conditional_totals() {
    let mut vm = workbook(&["Stock", "Report"]);
    fill(
        &mut vm,
        "Stock",
        &[
            &["code", "kind", "count"],
            &["x1", "bolt", "5"],
            &["x2", "nut", "7"],
            &["x3", "bolt", "11"],
        ],
    );
    fill(
        &mut vm,
        "Report",
        &[
            &["bolts", "=SUMIFS(Stock!C2:C4,Stock!B2:B4,\"bolt\")"],
            &["lines", "=COUNTIF(Stock!B2:B4,\"bolt\")"],
            &["x2", "=VLOOKUP(\"x2\",Stock!A2:C4,3,FALSE)"],
        ],
    );
    let vm = reopen(vm, "stock.xlsx");
    assert_eq!(number(&vm, "Report", 1, 2), 16.0);
    assert_eq!(number(&vm, "Report", 2, 2), 2.0);
    assert_eq!(number(&vm, "Report", 3, 2), 7.0);
}

#[test]
fn payroll_dates_rounding_and_conditions() {
    let mut vm = workbook(&["Pay"]);
    fill(
        &mut vm,
        "Pay",
        &[
            &["joined", "hours", "rate", "pay", "years"],
            &[
                "=DATE(2020,4,1)",
                "170",
                "12.345",
                "=ROUND(IF(B2>160,160*C2+(B2-160)*C2*1.25,B2*C2),2)",
                "=YEAR(DATE(2027,1,1))-YEAR(A2)",
            ],
            &[
                "=DATE(2025,10,1)",
                "150",
                "12.345",
                "=ROUND(IF(B3>160,160*C3+(B3-160)*C3*1.25,B3*C3),2)",
                "=YEAR(DATE(2027,1,1))-YEAR(A3)",
            ],
        ],
    );
    vm.set_number_format_on_sheet("pay", 2, 1, 3, 1, "yyyy-mm-dd");
    let vm = reopen(vm, "pay.xlsx");
    assert_eq!(number(&vm, "Pay", 2, 4), 2129.51);
    assert_eq!(number(&vm, "Pay", 3, 4), 1851.75);
    assert_eq!(number(&vm, "Pay", 3, 5), 2.0);
}

#[test]
fn budget_scenario_and_its_dependents() {
    let mut vm = workbook(&["Plan"]);
    fill(
        &mut vm,
        "Plan",
        &[
            &["growth", "0.1"],
            &["revenue", "1000"],
            &["next", "=B2*(1+B1)"],
            &["profit", "=B3-900"],
        ],
    );
    let links = analysis::trace(&vm, None, (1, 2), 5).unwrap();
    assert_eq!(links.dependents.len(), 2);
    let mut vm = reopen(vm, "plan.xlsx");
    let mut high = vm.fork();
    high.set_cell_value(1, 2, Variant::Float(0.2)).unwrap();
    high.recalculate_all_with_spills().unwrap();
    assert_eq!(number(&high, "Plan", 4, 2), 300.0);
    let diff = analysis::diff(&mut vm, &mut high);
    assert_eq!(diff.counts.get("value"), Some(&3));
    assert_eq!(diff.counts.get("formula"), None);
}

#[test]
fn macro_report_survives_saving() {
    let mut vm = workbook(&["Data"]);
    fill(&mut vm, "Data", &[&["n"], &["1"], &["2"], &["3"]]);
    let program = parser::parse(
        "Sub Report()\n\
         Dim last As Long, i As Long\n\
         last = Cells(Rows.Count, 1).End(xlUp).Row\n\
         For i = 2 To last\n\
         Cells(i, 2).Formula = \"=A\" & i & \"*10\"\n\
         Next\n\
         Cells(1, 2).Value = \"tens\"\n\
         Range(\"A1:B1\").Font.Bold = True\n\
         End Sub\n",
    )
    .unwrap();
    vm.run_sub(&program, "Report").unwrap();
    let vm = reopen(vm, "report.xlsx");
    assert_eq!(number(&vm, "Data", 4, 2), 30.0);
}

#[test]
fn multilingual_sheets_and_headers() {
    let mut vm = workbook(&["売上", "汇总", "Übersicht"]);
    fill(
        &mut vm,
        "売上",
        &[&["品目", "金額"], &["りんご", "120"], &["みかん", "80"]],
    );
    fill(&mut vm, "汇总", &[&["合计", "=SUM('売上'!B2:B3)"]]);
    fill(&mut vm, "Übersicht", &[&["Größe", "='汇总'!B1*2"]]);
    let vm = reopen(vm, "multi.xlsx");
    assert_eq!(number(&vm, "汇总", 1, 2), 200.0);
    assert_eq!(number(&vm, "Übersicht", 1, 2), 400.0);
}
