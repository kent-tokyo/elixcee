//! Macros written the way Visio projects write them: several modules, events,
//! host-typed variables and long member chains.
#![cfg(feature = "host")]

use elixcee::parser::{Program, parse_for_host};
use elixcee::types::Variant;
use elixcee::vm::Vm;
use elixcee::vm::host::{HostEvent, HostValue};
use std::sync::{Arc, Mutex};

#[allow(dead_code)]
#[path = "support/visio_mock.rs"]
mod visio_mock;
use visio_mock::{Drawing, Mock, PAGE, SHAPE};

/// Runs `Main` of a project; modules whose source starts with `VERSION` are
/// class modules. Returns the `MsgBox` texts.
fn run(modules: &[(&str, &str)]) -> Result<Vec<String>, String> {
    let modules = modules
        .iter()
        .map(|(name, code)| Ok((name.to_string(), parse_for_host(code)?)))
        .collect::<Result<Vec<(String, Program)>, String>>()?;
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.set_host(Box::new(Mock(Arc::new(Mutex::new(Drawing::default())))));
    vm.run_sub_multi(&modules, "Main")?;
    assert_eq!(vm.skipped_statements().len(), 0, "a statement was skipped");
    Ok(vm.take_messages())
}

fn class(body: &str) -> String {
    format!("VERSION 1.0 CLASS\n{body}")
}

/// Runs one standard module and checks the messages it shows.
#[track_caller]
fn shows(body: &str, expected: &[&str]) {
    let messages = run(&[("m", body)]).unwrap_or_else(|error| panic!("{error}"));
    assert_eq!(messages, expected);
}

/// Runs one `Sub Main` body and checks the messages it shows.
#[track_caller]
fn main_shows(body: &str, expected: &[&str]) {
    shows(&format!("Sub Main()\n{body}\nEnd Sub\n"), expected);
}

#[track_caller]
fn main_fails(body: &str, expected: &str) {
    let code = format!("Sub Main()\n{body}\nEnd Sub\n");
    let error = run(&[("m", &code)]).expect_err("should fail");
    assert!(error.contains(expected), "{error}");
}

#[test]
fn class_events_reach_every_with_events_variable() {
    let button = class(
        "Public Event Clicked(ByVal n As Long, ByRef Cancel As Boolean)\n\
         Public Function Press(n)\n    Dim stopped As Boolean\n    stopped = False\n    RaiseEvent Clicked(n, stopped)\n    Press = stopped\nEnd Function\n",
    );
    let sink = class(
        "Public WithEvents b As CButton\nPublic Name As String\n\
         Private Sub b_Clicked(ByVal n As Long, Cancel As Boolean)\n    MsgBox Name & \":\" & n & \" \" & Cancel\n    If n > 1 Then Cancel = True\nEnd Sub\n",
    );
    let main = "Sub Main()\n    Dim q As New CButton\n    Dim a As New CSink\n    Dim c As New CSink\n    a.Name = \"a\"\n    c.Name = \"c\"\n    Set a.b = q\n    Set c.b = q\n    MsgBox q.Press(1)\n    MsgBox q.Press(2)\n    Set a.b = Nothing\n    MsgBox q.Press(3)\nEnd Sub\n";
    let messages = run(&[("CButton", &button), ("CSink", &sink), ("m", main)]).expect("run");
    assert_eq!(
        messages,
        [
            "a:1 False",
            "c:1 False",
            "False",
            "a:2 False",
            "c:2 True",
            "True",
            "c:3 False",
            "True"
        ]
    );
}

#[test]
fn a_with_events_field_inside_the_class_and_its_own_module_variable() {
    let source = class("Public Event Done()\nPublic Sub Go()\n    RaiseEvent Done\nEnd Sub\n");
    let sink = class(
        "Private WithEvents s As CSource\nPrivate hits As Long\n\
         Public Sub Watch(source As CSource)\n    Set s = source\nEnd Sub\n\
         Private Sub s_Done()\n    hits = hits + 1\n    MsgBox hits\nEnd Sub\n",
    );
    let main = "Sub Main()\n    Dim source As New CSource\n    Dim sink As New CSink\n    source.Go\n    sink.Watch source\n    source.Go\n    source.Go\nEnd Sub\n";
    let messages = run(&[("CSource", &source), ("CSink", &sink), ("m", main)]).expect("run");
    assert_eq!(messages, ["1", "2"]);
}

#[test]
fn event_mistakes_are_errors() {
    for (body, expected) in [
        (
            "Public Sub Go()\n    RaiseEvent Missing\nEnd Sub\n",
            "not declared",
        ),
        (
            "Public Event E(x)\nPublic Sub Go()\n    RaiseEvent E\nEnd Sub\n",
            "expects 1 argument",
        ),
    ] {
        let source = class(body);
        let main = "Sub Main()\n    Dim s As New CSource\n    s.Go\nEnd Sub\n";
        let error = run(&[("CSource", &source), ("m", main)]).expect_err("should fail");
        assert!(error.contains(expected), "{error}");
    }
    for module in [
        "Public Event E()\nSub Main()\nEnd Sub\n",
        "Private WithEvents x As Visio.Application\nSub Main()\nEnd Sub\n",
    ] {
        let error = run(&[("m", module)]).expect_err("should fail");
        assert!(error.contains("only valid in a class module"), "{error}");
    }
    main_fails("RaiseEvent Anything", "only valid in a class module");
}

#[test]
fn host_types_in_module_variables_classes_and_arrays() {
    shows(
        "Public g As Visio.Page\nPrivate app As Visio.Application\n\
         Sub Main()\n    Set g = ActivePage\n    Set app = Application\n    Show\nEnd Sub\n\
         Sub Show()\n    MsgBox TypeName(g) & \" \" & app.ActivePage.Shapes.Count\nEnd Sub\n",
        &["Page 0"],
    );
    let holder = class(
        "Private mApp As Visio.Application\n\
         Public Sub Init(a As Visio.Application)\n    Set mApp = a\nEnd Sub\n\
         Public Property Get App() As Visio.Application\n    Set App = mApp\nEnd Property\n\
         Public Property Set App(a As Visio.Application)\n    Set mApp = a\nEnd Property\n\
         Public Sub Report()\n    MsgBox mApp.ActivePage.Shapes.Count\nEnd Sub\n",
    );
    let main = "Sub Main()\n    Dim h As New CHolder\n    h.Init Application\n    h.Report\n    Set h.App = Application\n    MsgBox TypeName(h.App)\n    MsgBox h.App.ActivePage.Shapes.Count\nEnd Sub\n";
    assert_eq!(
        run(&[("CHolder", &holder), ("m", main)]).expect("run"),
        ["0", "Application", "0"]
    );
    main_shows(
        "Dim a(1 To 2) As Visio.Page\nSet a(1) = ActivePage\nMsgBox a(1).Shapes.Count",
        &["0"],
    );
    main_shows("Dim v\nSet v = ActivePage\nMsgBox v.Shapes.Count", &["0"]);
}

#[test]
fn member_chains_in_with_blocks_and_from_functions() {
    main_shows(
        "Set s = ActivePage.DrawRectangle(0, 0, 1, 1)\nWith s\n    .Text = \"a\"\n    .CellsU(\"Width\").FormulaU = \"3 in\"\n    With .CellsU(\"Width\")\n        MsgBox .ResultIU\n    End With\nEnd With",
        &["3"],
    );
    main_shows(
        "With Application.ActivePage\n    Set s = .DrawRectangle(0, 0, 1, 1)\n    .Shapes(1).Text = \"q\"\n    MsgBox .Shapes(1).Text\n    For Each t In .Shapes\n        MsgBox t.Text\n    Next\nEnd With",
        &["q", "q"],
    );
    shows(
        "Function Pg() As Visio.Page\n    Set Pg = ActivePage\nEnd Function\n\
         Sub Main()\n    MsgBox Pg().Shapes.Count\n    MsgBox Pg.Shapes.Count\nEnd Sub\n",
        &["0", "0"],
    );
}

#[test]
fn named_arguments_type_tests_and_call_by_name() {
    main_shows(
        "Set s = ActivePage.DrawRectangle(x1:=0, y1:=0, x2:=1, y2:=1)\nMsgBox TypeName(s)",
        &["Shape"],
    );
    main_shows(
        "Set a = ActivePage\nIf TypeOf a Is Visio.Page Then MsgBox \"page\"\nIf TypeOf a Is Shape Then MsgBox \"shape\"",
        &["page"],
    );
    main_shows(
        "Set s = ActivePage.DrawRectangle(0, 0, 1, 1)\nCallByName s, \"Text\", VbLet, \"x\"\nMsgBox CallByName(s, \"Text\", VbGet)",
        &["x"],
    );
    let counter = class(
        "Public Total As Long\nPublic Sub Add(n)\n    Total = Total + n\nEnd Sub\nPublic Function Twice()\n    Twice = Total * 2\nEnd Function\n",
    );
    let main = "Sub Main()\n    Dim c As New CCounter\n    CallByName c, \"Add\", VbMethod, 2\n    CallByName c, \"Add\", VbMethod, 3\n    MsgBox CallByName(c, \"Total\", VbGet)\n    MsgBox CallByName(c, \"Twice\", VbMethod)\n    CallByName c, \"Total\", VbLet, 1\n    MsgBox c.Total\nEnd Sub\n";
    assert_eq!(
        run(&[("CCounter", &counter), ("m", main)]).expect("run"),
        ["5", "10", "1"]
    );
}

#[test]
fn what_is_not_supported_says_so() {
    main_fails(
        "Set s = ActivePage.DrawRectangle(0, 0, 1, 1)\ns.Delete Force:=True",
        "named arguments",
    );
    main_fails(
        "Set s = ActivePage.DrawRectangle(0, 0, 1, 1)\nActivePage.Shapes(1).Data(1) = \"x\"",
        "read-only",
    );
    main_fails("x = AddressOf Main", "AddressOf is not supported");
    let code = "Type T\n    p As Visio.Page\nEnd Type\nSub Main()\n    Dim t As T\n    Set t.p = ActivePage\nEnd Sub\n";
    let error = run(&[("m", code)]).expect_err("should fail");
    assert!(error.contains("user-defined type"), "{error}");
}

/// A sink class connected to the page from a module variable, as a Visio
/// project does in `Document_DocumentOpened`.
fn sink_project() -> Vec<(String, Program)> {
    let sink = class(
        "Private WithEvents pg As Visio.Page\nPublic Seen As String\n\
         Public Sub Watch()\n    Set pg = ActivePage\nEnd Sub\n\
         Private Sub pg_ShapeAdded(ByVal shape As Visio.Shape)\n    Seen = Seen & shape.ID & \";\"\n    shape.Text = \"seen\"\nEnd Sub\n\
         Private Function pg_QueryCancelPageDelete(ByVal p As Visio.Page) As Boolean\n    pg_QueryCancelPageDelete = (Seen <> \"\")\nEnd Function\n",
    );
    let main = "Public sink As CSink\n\
                Sub Main()\n    Set sink = New CSink\n    sink.Watch\nEnd Sub\n\
                Sub Draw()\n    ActivePage.DrawRectangle 0, 0, 1, 1\n    MsgBox sink.Seen & ActivePage.Shapes(1).Text\nEnd Sub\n\
                Sub Report()\n    MsgBox sink.Seen\nEnd Sub\n";
    [("CSink", sink.as_str()), ("m", main)]
        .iter()
        .map(|(name, code)| (name.to_string(), parse_for_host(code).expect("parse")))
        .collect()
}

fn vm_with(drawing: &Arc<Mutex<Drawing>>) -> Vm {
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.set_host(Box::new(Mock(drawing.clone())));
    vm
}

#[test]
fn host_events_reach_with_events_variables() {
    let project = sink_project();
    let drawing = Arc::new(Mutex::new(Drawing::default()));
    drawing.lock().unwrap().emit = true;
    let mut vm = vm_with(&drawing);
    let page = HostValue::Object(PAGE);
    let ask = HostEvent::new(PAGE, "QueryCancelPageDelete", vec![page]);

    // Nothing is connected yet.
    assert_eq!(vm.raise_host_event(&project, &ask).unwrap().handlers, 0);
    vm.run_sub_multi(&project, "Main").expect("connect");
    let answer = vm.raise_host_event(&project, &ask).expect("ask");
    assert_eq!(answer.handlers, 1);
    assert_eq!(answer.value, Some(Variant::Boolean(false)));

    // Raised while the macro runs: handled before its next statement.
    assert_eq!(vm.run_host_sub_multi(&project, "Draw", &[]), Ok(true));
    assert_eq!(vm.take_messages(), ["1;seen"]);
    assert_eq!(
        vm.raise_host_event(&project, &ask).unwrap().value,
        Some(Variant::Boolean(true))
    );

    // Raised by the user's own action in the application.
    drawing.lock().unwrap().shapes.insert(7, Default::default());
    let added = HostEvent::new(PAGE, "ShapeAdded", vec![HostValue::Object(SHAPE + 7)]);
    assert_eq!(vm.raise_host_event(&project, &added).unwrap().handlers, 1);
    assert_eq!(vm.run_host_sub_multi(&project, "Report", &[]), Ok(true));
    assert_eq!(vm.take_messages(), ["1;7;"]);
    assert_eq!(drawing.lock().unwrap().shapes[&7].text, "seen");

    assert_eq!(vm.run_host_sub_multi(&project, "Missing", &[]), Ok(false));
    vm.enable_events = false;
    assert_eq!(vm.raise_host_event(&project, &added).unwrap().handlers, 0);
}
