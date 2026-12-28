//! A Visio-like mock application driven by macros, through the public API.
#![cfg(feature = "host")]

use elixcee::parser::{parse, parse_for_host};
use elixcee::types::Variant;
use elixcee::vm::Vm;
use elixcee::vm::host::{HostError, HostValue, VbaHost};
use std::collections::BTreeMap;
use std::sync::{Arc, Mutex};

const APP: u64 = 1;
const PAGE: u64 = 2;
const SHAPES: u64 = 3;
/// Shape `n` has id `SHAPE + n`; its cell object has `CELL + n * 16 + k`.
const SHAPE: u64 = 1000;
const CELL: u64 = 100_000;
const CELL_NAMES: [&str; 2] = ["width", "height"];

#[derive(Default)]
struct Shape {
    text: String,
    cells: [String; 2],
}

#[derive(Default)]
struct Drawing {
    shapes: BTreeMap<u64, Shape>,
    next: u64,
}

struct Mock(Arc<Mutex<Drawing>>);

fn vba_to_str(value: &Variant) -> String {
    value.to_string()
}

fn text(value: &HostValue) -> Result<String, HostError> {
    match value {
        HostValue::Value(value) => Ok(vba_to_str(value)),
        _ => Err("expected a value".into()),
    }
}

fn value(value: Variant) -> Result<HostValue, HostError> {
    Ok(HostValue::Value(value))
}

impl VbaHost for Mock {
    fn global(&mut self, name: &str) -> Option<u64> {
        match name {
            "application" | "visio" => Some(APP),
            "activepage" => Some(PAGE),
            _ => None,
        }
    }

    fn constant(&mut self, name: &str) -> Option<Variant> {
        (name == "vissectionobject").then_some(Variant::Integer(1))
    }

    fn get(
        &mut self,
        object: u64,
        member: &str,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        let mut drawing = self.0.lock().unwrap();
        let missing = || Err(HostError::new(438, format!("unknown member '{member}'")));
        match object {
            APP if member == "activepage" => Ok(HostValue::Object(PAGE)),
            PAGE => match member {
                "shapes" if args.is_empty() => Ok(HostValue::Object(SHAPES)),
                "shapes" => {
                    let index: u64 = text(&args[0])?.parse().map_err(|_| "bad index")?;
                    drawing
                        .shapes
                        .keys()
                        .nth(index as usize - 1)
                        .map(|n| HostValue::Object(SHAPE + n))
                        .ok_or_else(|| "Subscript out of range".into())
                }
                "drawrectangle" => {
                    drawing.next += 1;
                    let n = drawing.next;
                    drawing.shapes.insert(n, Shape::default());
                    Ok(HostValue::Object(SHAPE + n))
                }
                _ => missing(),
            },
            SHAPES => match member {
                "count" => value(Variant::Integer(drawing.shapes.len() as i64)),
                "item" => {
                    let index: usize = text(&args[0])?.parse().map_err(|_| "bad index")?;
                    drawing
                        .shapes
                        .keys()
                        .nth(index - 1)
                        .map(|n| HostValue::Object(SHAPE + n))
                        .ok_or_else(|| "Subscript out of range".into())
                }
                _ => missing(),
            },
            CELL.. => {
                let (n, k) = ((object - CELL) / 16, ((object - CELL) % 16) as usize);
                let cell = &drawing.shapes.get(&n).ok_or("deleted shape")?.cells[k];
                match member {
                    "formulau" | "formula" => value(Variant::Str(cell.clone().into())),
                    "resultiu" => value(Variant::Float(
                        cell.trim_end_matches(" in").parse().unwrap_or(0.0),
                    )),
                    _ => missing(),
                }
            }
            SHAPE.. => {
                let n = object - SHAPE;
                let shape = drawing.shapes.get(&n).ok_or("deleted shape")?;
                match member {
                    "text" => value(Variant::Str(shape.text.clone().into())),
                    "id" => value(Variant::Integer(n as i64)),
                    "cellsu" | "cells" => {
                        let name = text(&args[0])?.to_lowercase();
                        let k = CELL_NAMES
                            .iter()
                            .position(|cell| *cell == name)
                            .ok_or("no such cell")?;
                        Ok(HostValue::Object(CELL + n * 16 + k as u64))
                    }
                    "delete" => {
                        drawing.shapes.remove(&n);
                        value(Variant::Empty)
                    }
                    _ => missing(),
                }
            }
            _ => missing(),
        }
    }

    fn set(
        &mut self,
        object: u64,
        member: &str,
        _args: &[HostValue],
        new: HostValue,
    ) -> Result<(), HostError> {
        let mut drawing = self.0.lock().unwrap();
        let new = text(&new)?;
        if object >= CELL {
            let (n, k) = ((object - CELL) / 16, ((object - CELL) % 16) as usize);
            drawing.shapes.get_mut(&n).ok_or("deleted shape")?.cells[k] = new;
        } else if member == "text" {
            drawing
                .shapes
                .get_mut(&(object - SHAPE))
                .ok_or("deleted shape")?
                .text = new;
        } else {
            return Err(format!("'{member}' is read-only").into());
        }
        Ok(())
    }

    fn items(&mut self, object: u64) -> Result<Vec<HostValue>, HostError> {
        if object != SHAPES {
            return Err("not a collection".into());
        }
        let drawing = self.0.lock().unwrap();
        Ok(drawing
            .shapes
            .keys()
            .map(|n| HostValue::Object(SHAPE + n))
            .collect())
    }

    fn type_name(&mut self, object: u64) -> String {
        match object {
            APP => "Application",
            PAGE => "Page",
            SHAPES => "Shapes",
            CELL.. => "Cell",
            _ => "Shape",
        }
        .into()
    }
}

/// Runs `code` against a fresh mock; returns the VM and the drawing.
fn run(code: &str) -> (Vm, Arc<Mutex<Drawing>>, Result<(), String>) {
    let program = parse_for_host(code).expect("parse");
    let drawing = Arc::new(Mutex::new(Drawing::default()));
    let mut vm = Vm::new();
    vm.set_host(Box::new(Mock(drawing.clone())));
    let result = vm.run_sub(&program, "Main");
    (vm, drawing, result)
}

fn var(vm: &Vm, name: &str) -> String {
    vba_to_str(&vm.variables[name])
}

fn code_text() -> &'static str {
    r##"
Function Label(s, i)
    Label = s.Text & "#" & i
End Function

Sub Rename(s As Object, t)
    s.Text = t
End Sub

Sub Main()
    Dim pg As Object, s As Object
    Set pg = Application.ActivePage
    For i = 1 To 3
        Set s = pg.DrawRectangle(0, 0, i, i)
        s.Text = "box" & i
        s.CellsU("Width").FormulaU = i & " in"
    Next i
    total = 0
    For Each s In pg.Shapes
        total = total + s.CellsU("Width").ResultIU
    Next
    count1 = pg.Shapes.Count
    With ActivePage.Shapes(1)
        .Text = "first"
        seen = .Text
    End With
    ActivePage.Shapes(2).Text = "second"
    Set s = Application.ActivePage.Shapes.Item(2)
    second = Label(s, 2)
    Call Rename(s, "renamed")
    renamed = s.Text
    Dim c As New Collection
    c.Add pg.Shapes(3)
    Set s = c(1)
    third = s.Text
    kind = TypeName(s) & "," & TypeName(pg)
    s.Delete
    count2 = Application.ActivePage.Shapes.Count
    names = ""
    For Each s In Visio.ActivePage.Shapes
        names = names & s.Text & ";"
    Next
    On Error Resume Next
    x = pg.NoSuchThing
    failed = Err.Number <> 0
    On Error GoTo 0
    none = pg Is Nothing
    Dim all As Object
    Set all = pg.Shapes
    Set s = all(1)
    all(2).Text = "renamed"
    byDefault = all(2).Text
    direct = Label(pg.Shapes(1), 9)
    section = visSectionObject
    On Error Resume Next
    pg.NoSuchThing
    number = Err.Number
    On Error GoTo 0
End Sub

"##
}

#[test]
fn macro_drives_a_non_excel_application() {
    let (vm, drawing, result) = run(code_text());
    if let Err(e) = &result {
        let span = vm.current_span().unwrap();
        panic!(
            "{e}: {:?}",
            &code_text()[span.start as usize..span.end as usize]
        );
    }
    assert_eq!(var(&vm, "total"), "6");
    assert_eq!(var(&vm, "count1"), "3");
    assert_eq!(var(&vm, "seen"), "first");
    assert_eq!(var(&vm, "second"), "second#2");
    assert_eq!(var(&vm, "renamed"), "renamed");
    assert_eq!(var(&vm, "third"), "box3");
    assert_eq!(var(&vm, "kind"), "Shape,Page");
    assert_eq!(var(&vm, "count2"), "2");
    assert_eq!(var(&vm, "names"), "first;renamed;");
    assert_eq!(var(&vm, "failed"), "True");
    assert_eq!(var(&vm, "none"), "False");
    assert_eq!(var(&vm, "bydefault"), "renamed");
    assert_eq!(var(&vm, "direct"), "first#9");
    assert_eq!(var(&vm, "section"), "1");
    assert_eq!(var(&vm, "number"), "438");
    assert_eq!(drawing.lock().unwrap().shapes.len(), 2);
    // Nothing reached the spreadsheet.
    assert!(
        vm.sheet_names()
            .iter()
            .all(|name| { vm.sheet_used_range(&name.to_lowercase()).is_none() })
    );
}

#[test]
fn ordinary_parsing_is_unchanged() {
    let code = "Sub Main()\n    ActivePage.Shapes(1).Text = \"b\"\nEnd Sub\n";
    assert!(parse(code).is_err());
    assert!(parse_for_host(code).is_ok());
}

#[test]
fn excel_objects_are_hidden_in_host_mode() {
    for line in [
        "Range(\"A1\").Value = 1",
        "x = Cells(1, 1)",
        "Set s = ActiveSheet",
        "x = Application.WorksheetFunction.Sum(1, 2)",
        "For Each w In Worksheets\n    Next",
    ] {
        let code = format!("Sub Main()\n    {line}\nEnd Sub\n");
        assert!(parse(&code).is_ok(), "{line}");
        assert!(parse_for_host(&code).is_err(), "{line}");
    }
    let code = "Sub Main()\n    x = shape.Cells(\"Width\")\n    rows = 2\nEnd Sub\n";
    assert!(parse_for_host(code).is_ok());
}

#[test]
fn the_host_raises_events() {
    let program = parse_for_host(
        "Sub Document_ShapeAdded(ByVal shape As Visio.Shape)\n    shape.Text = \"added\"\nEnd Sub\n",
    )
    .expect("parse");
    let drawing = Arc::new(Mutex::new(Drawing::default()));
    drawing.lock().unwrap().shapes.insert(1, Shape::default());
    let mut vm = Vm::new();
    vm.set_host(Box::new(Mock(drawing.clone())));
    let args = [HostValue::Object(SHAPE + 1)];
    assert_eq!(
        vm.run_host_sub(&program, "Document_ShapeAdded", &args),
        Ok(true)
    );
    assert_eq!(vm.run_host_sub(&program, "Document_Saved", &[]), Ok(false));
    assert_eq!(drawing.lock().unwrap().shapes[&1].text, "added");
}

#[test]
fn declared_host_types() {
    let (vm, _, result) = run(
        "Sub Main()\n    Dim s As Visio.Shape\n    Set s = ActivePage.DrawRectangle(0, 0, 1, 1)\n    k = TypeName(s)\n    Dim t As Shape\n    Set t = s\n    j = TypeName(t)\nEnd Sub\n",
    );
    result.expect("run");
    assert_eq!(var(&vm, "k"), "Shape");
    assert_eq!(var(&vm, "j"), "Shape");
}

/// A host that implements only the two required methods.
struct Minimal;

impl VbaHost for Minimal {
    fn global(&mut self, name: &str) -> Option<u64> {
        (name == "application").then_some(APP)
    }

    fn get(&mut self, _: u64, member: &str, _: &[HostValue]) -> Result<HostValue, HostError> {
        match member {
            "page" => Ok(HostValue::Object(PAGE)),
            _ => Err("no such member".into()),
        }
    }
}

#[test]
fn default_methods_report_that_nothing_is_supported() {
    for (body, expected) in [
        ("Application.Page.Name = 1", "'name' can't be set"),
        ("For Each s In Application.Page\nNext", "not a collection"),
        ("Set p = Application.Page\nMsgBox TypeName(p)", ""),
        ("x = Application.Missing", "no such member"),
    ] {
        let program = parse_for_host(&format!("Sub T()\n{body}\nEnd Sub\n")).unwrap();
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        vm.set_host(Box::new(Minimal));
        match vm.run_sub(&program, "T") {
            Ok(()) => {
                assert!(expected.is_empty(), "{body} ran");
                assert_eq!(vm.take_messages(), vec!["Object".to_string()]);
            }
            Err(error) => assert!(!expected.is_empty() && error.contains(expected), "{error}"),
        }
    }
}
