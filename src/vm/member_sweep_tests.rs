//! Every object-model member name the VM knows, tried on every kind of
//! object as a read, a write and a call. Most combinations are errors; what
//! is asserted is that none of them panics, hangs or overflows the stack.

use super::*;
use crate::parser;

const SETUP: &str = "Range(\"A1:C3\").Value = 1\n\
Range(\"A1:C1\").Value = Array(\"Name\", \"Qty\", \"Day\")\n\
Dim ws As Worksheet\nSet ws = ActiveSheet\n\
Dim r As Range\nSet r = Range(\"A1:C3\")\n\
Set d = CreateObject(\"Scripting.Dictionary\")\nd(\"a\") = 1\n\
Dim c As New Collection\nc.Add 1\n";

/// (statements that make the object, expression naming it)
const OBJECTS: &[(&str, &str)] = &[
    ("", "r"),
    ("", "ws"),
    ("", "Range(\"B2\")"),
    ("", "Cells(2, 2)"),
    ("", "ActiveSheet"),
    ("", "Application"),
    ("", "ThisWorkbook"),
    ("", "Worksheets"),
    ("", "Worksheets(1)"),
    ("", "Workbooks"),
    ("", "d"),
    ("", "c"),
    ("", "r.Font"),
    ("", "r.Interior"),
    ("", "r.Borders"),
    ("", "r.Borders(9)"),
    ("", "r.Validation"),
    ("", "r.FormatConditions"),
    (
        "r.FormatConditions.Add 2, , \"=1\"\n",
        "r.FormatConditions(1)",
    ),
    ("", "r.Areas"),
    ("", "r.Rows"),
    ("", "r.Columns"),
    ("", "r.EntireRow"),
    ("", "ws.PageSetup"),
    ("", "ws.Names"),
    ("", "ActiveWorkbook.Names"),
    ("", "ws.Tab"),
    ("", "ws.Hyperlinks"),
    ("", "ws.Sort"),
    ("", "ws.Sort.SortFields"),
    ("ws.Sort.SortFields.Add r\n", "ws.Sort.SortFields.Item(1)"),
    ("r.AutoFilter\n", "ws.AutoFilter"),
    ("", "ws.ListObjects"),
    ("Set lo = ws.ListObjects.Add(1, r, , 1)\n", "lo"),
    ("Set lo = ws.ListObjects.Add(1, r, , 1)\n", "lo.ListRows"),
    ("Set lo = ws.ListObjects.Add(1, r, , 1)\n", "lo.ListColumns"),
    ("Set lo = ws.ListObjects.Add(1, r, , 1)\n", "lo.ListRows(1)"),
    (
        "Set lo = ws.ListObjects.Add(1, r, , 1)\n",
        "lo.ListColumns(1)",
    ),
    ("", "Err"),
    ("", "Debug"),
    ("", "WorksheetFunction"),
];

fn member_names() -> Vec<String> {
    let sources = [
        include_str!("object_chain.rs"),
        include_str!("object_eval.rs"),
        include_str!("../../crates/elixcee-vba/src/vm/exec_object.rs"),
        include_str!("exec_range.rs"),
        include_str!("exec_sheet.rs"),
        include_str!("formatting.rs"),
        include_str!("range_rules.rs"),
        include_str!("range_sort.rs"),
        include_str!("range_ops.rs"),
        include_str!("tables.rs"),
        include_str!("filters.rs"),
        include_str!("page_setup.rs"),
        include_str!("sheet_api.rs"),
        include_str!("sheet_ops.rs"),
        include_str!("sheet_management.rs"),
        include_str!("../../crates/elixcee-vba/src/vm/vba_collections.rs"),
        include_str!("workbooks.rs"),
        include_str!("../../crates/elixcee-vba/src/vm/with_blocks.rs"),
        include_str!("borders.rs"),
        include_str!("../../crates/elixcee-vba/src/vm/eval_expr.rs"),
        include_str!("excel_eval.rs"),
    ];
    let mut names = std::collections::BTreeSet::new();
    for source in sources {
        for piece in source.split('"').skip(1).step_by(2) {
            if (3..30).contains(&piece.len()) && piece.chars().all(|c| c.is_ascii_lowercase()) {
                names.insert(piece.to_string());
            }
        }
    }
    names.into_iter().collect()
}

fn run(body: &str) {
    let source = format!("Sub T()\n{body}\nEnd Sub\n");
    let Ok(program) = parser::parse(&source) else {
        return;
    };
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.deadline = Some(std::time::Instant::now() + std::time::Duration::from_secs(2));
    let _ = vm.run_sub(&program, "T");
}

fn uses(object: &str, member: &str) -> Vec<String> {
    let m = format!("{object}.{member}");
    vec![
        format!("x = {m}"),
        format!("x = {m}(1)"),
        format!("x = {m}.Count"),
        format!("x = {m}.Address"),
        format!("Set x = {m}\ny = x.Count"),
        format!("Set x = {m}(\"a\")"),
        format!("{m} = 1"),
        format!("{m} = \"a\""),
        format!("{m} = True"),
        m.clone(),
        format!("{m} 1"),
        format!("{m} \"a\", 2"),
        format!("{m} r"),
        format!("{m} Name:=1"),
        format!("With {object}\n.{member} = 2\nx = .{member}\n.{member}\nEnd With"),
    ]
}

fn sweep(part: usize, parts: usize) {
    let names = member_names();
    for (index, (make, object)) in OBJECTS.iter().enumerate() {
        if index % parts != part {
            continue;
        }
        for member in &names {
            for usage in uses(object, member) {
                let body = format!("{SETUP}{make}{usage}");
                if std::env::var_os("SWEEP_TRACE").is_some() {
                    eprintln!("@@{object} {usage:?}");
                }
                run(&body);
            }
        }
    }
}

macro_rules! parts {
    ($($name:ident $n:literal),*) => {$(
        #[test]
        fn $name() {
            sweep($n, 4);
        }
    )*};
}

parts!(objects_a 0, objects_b 1, objects_c 2, objects_d 3);
