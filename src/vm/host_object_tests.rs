//! A Visio-like mock application driven by macros.

use super::host_object::{HostValue, VbaHost};
use super::*;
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

fn text(value: &HostValue) -> Result<String, String> {
    match value {
        HostValue::Value(value) => Ok(vba_to_str(value)),
        HostValue::Object(_) => Err("expected a value".into()),
    }
}

fn value(value: Variant) -> Result<HostValue, String> {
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

    fn get(&mut self, object: u64, member: &str, args: &[HostValue]) -> Result<HostValue, String> {
        let mut drawing = self.0.lock().unwrap();
        let missing = || Err(format!("unknown member '{member}'"));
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
    ) -> Result<(), String> {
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
            return Err(format!("'{member}' is read-only"));
        }
        Ok(())
    }

    fn items(&mut self, object: u64) -> Result<Vec<HostValue>, String> {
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
    let program = crate::parser::parse_for_host(code).expect("parse");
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
Function Label(s As Object, i)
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
    Set s = pg.Shapes(3)
    c.Add s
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
    assert!(crate::parser::parse(code).is_err());
    assert!(crate::parser::parse_for_host(code).is_ok());
}

#[test]
#[ignore = "timing, run by hand in release"]
fn host_call_cost() {
    let code = "Sub Main()\n Set s = ActivePage.DrawRectangle(0,0,1,1)\n For i = 1 To 100000\n s.Text = \"a\"\n t = s.Text\n Next\nEnd Sub\n";
    let mut best = f64::MAX;
    for _ in 0..10 {
        let start = std::time::Instant::now();
        run(code).2.expect("run");
        best = best.min(start.elapsed().as_secs_f64() * 1e3);
    }
    println!("200000 host accesses: {best:.1} ms");
}
