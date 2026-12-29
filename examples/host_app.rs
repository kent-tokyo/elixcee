//! A tiny drawing application driven by a VBA project.
//!
//! `cargo run --example host_app --features host`

use elixcee::parser::{Program, parse_for_host};
use elixcee::types::Variant;
use elixcee::vm::Vm;
use elixcee::vm::host::{HostError, HostEvent, HostValue, VbaHost};

const PAGE: u64 = 1;
/// Shape `n` has id `SHAPE + n`.
const SHAPE: u64 = 100;

#[derive(Default)]
struct Drawing {
    labels: Vec<String>,
    events: Vec<HostEvent>,
}

impl VbaHost for Drawing {
    fn global(&mut self, name: &str) -> Option<u64> {
        (name == "activepage").then_some(PAGE)
    }

    fn get(
        &mut self,
        object: u64,
        member: &str,
        _args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        match (object, member) {
            (PAGE, "addshape") => {
                self.labels.push(String::new());
                let shape = HostValue::Object(SHAPE + self.labels.len() as u64 - 1);
                self.events
                    .push(HostEvent::new(PAGE, "ShapeAdded", vec![shape.clone()]));
                Ok(shape)
            }
            (SHAPE.., "text") => {
                let label = &self.labels[(object - SHAPE) as usize];
                Ok(HostValue::Value(Variant::Str(label.as_str().into())))
            }
            _ => Err(HostError::new(438, format!("unknown member '{member}'"))),
        }
    }

    fn set(
        &mut self,
        object: u64,
        member: &str,
        _args: &[HostValue],
        value: HostValue,
    ) -> Result<(), HostError> {
        match (object, member, value) {
            (SHAPE.., "text", HostValue::Value(value)) => {
                self.labels[(object - SHAPE) as usize] = value.to_string();
                Ok(())
            }
            _ => Err(HostError::new(438, format!("'{member}' can't be set"))),
        }
    }

    // Matched against declared types: `As Visio.Shape` needs "Shape".
    fn type_name(&mut self, object: u64) -> String {
        if object == PAGE { "Page" } else { "Shape" }.to_string()
    }

    fn take_events(&mut self) -> Vec<HostEvent> {
        std::mem::take(&mut self.events)
    }
}

const SINK: &str = "VERSION 1.0 CLASS
Private WithEvents pg As Visio.Page
Private count As Long

Public Sub Watch()
    Set pg = ActivePage
End Sub

Private Sub pg_ShapeAdded(ByVal shape As Visio.Shape)
    count = count + 1
    shape.Text = \"Shape \" & count
End Sub
";

const MAIN: &str = "Public sink As CSink

Sub Main()
    Set sink = New CSink
    sink.Watch
    For i = 1 To 3
        Set s = ActivePage.AddShape()
        MsgBox s.Text
    Next i
End Sub
";

fn main() -> Result<(), String> {
    let project = [("CSink", SINK), ("Main", MAIN)]
        .iter()
        .map(|(name, code)| Ok((name.to_string(), parse_for_host(code)?)))
        .collect::<Result<Vec<(String, Program)>, String>>()?;
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.set_host(Box::new(Drawing::default()));
    vm.run_sub_multi(&project, "Main")?;
    for message in vm.take_messages() {
        println!("{message}");
    }
    Ok(())
}
