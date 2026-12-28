//! Runtime errors and less common paths of statements, procedure calls and
//! class members: each case runs `T` in a small program (with an optional
//! class module named `Thing`) and checks the error text or cell values.

use super::*;
use crate::parser;

const CLASS_HEAD: &str =
    "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = \"Thing\"\n";

fn run(main: &str, class: &str) -> Result<Vm, String> {
    let main_src = if main.contains("Sub T(") {
        format!("Attribute VB_Name = \"Main\"\n{main}\n")
    } else {
        format!("Attribute VB_Name = \"Main\"\nSub T()\n{main}\nEnd Sub\n")
    };
    let mut modules = vec![(
        "main".to_string(),
        parser::parse(&main_src).map_err(|e| e.to_string())?,
    )];
    if !class.is_empty() {
        let class_src = format!("{CLASS_HEAD}{class}\n");
        modules.push((
            "thing".to_string(),
            parser::parse(&class_src).map_err(|e| e.to_string())?,
        ));
    }
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.run_sub_multi(&modules, "T")?;
    Ok(vm)
}

#[track_caller]
fn fails(main: &str, class: &str, expected: &str) {
    match run(main, class) {
        Ok(_) => panic!("expected an error containing {expected:?}"),
        Err(e) => assert!(e.contains(expected), "error {e:?} lacks {expected:?}"),
    }
}

#[track_caller]
fn cells(main: &str, class: &str, a1: Variant, b1: Variant) {
    let vm = run(main, class).unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(vm.get_cell(1, 1), a1, "A1");
    assert_eq!(vm.get_cell(1, 2), b1, "B1");
}

#[test]
fn loop_and_lookup_errors() {
    fails("For i = 1 To 5 Step 0\nNext i", "", "step cannot be zero");
    fails("For Each x In Application\nNext x", "", "Nothing");
    fails("Call NoSuchThing", "", "'nosuchthing' not found");
    fails(
        "Dim c As New Collection\nc.Add 1, \"k\"\nc.Add 2, \"k\"",
        "",
        "already associated",
    );
    fails(
        "Dim c As New Collection\nc.Remove 5",
        "",
        "Invalid procedure call",
    );
    fails("Dim a(2)\na(5) = 1", "", "Subscript out of range");
    fails("Dim a(2)\nx = a(5)", "", "Subscript out of range");
    fails("x = 5\nx(1) = 2", "", "'x' is not an array");
    fails(
        "Set obj = Nothing\nobj.Foo = 1",
        "",
        "Object variable or With block variable not set",
    );
    fails(
        "Set obj = Nothing\nSet obj.Foo = Nothing",
        "",
        "Object variable or With block variable not set",
    );
}

#[test]
fn arrays_resize_and_erase() {
    cells(
        "Dim a() As Integer\nReDim a(1 To 3, 1 To 2)\na(3, 2) = 9\nRange(\"A1\").Value = a(3, 2)\n\
         ReDim Preserve a(1 To 3, 1 To 4)\nRange(\"B1\").Value = UBound(a, 2)",
        "",
        Variant::Integer(9),
        Variant::Integer(4),
    );
    cells(
        "Dim a(1 To 2) As String\nErase a\nRange(\"A1\").Value = \"[\" & a(1) & \"]\"",
        "",
        Variant::Str("[]".into()),
        Variant::Empty,
    );
    cells(
        "Dim x\nReDim Preserve x(3)",
        "",
        Variant::Empty,
        Variant::Empty,
    );
}

#[test]
fn worksheet_edits_through_statements() {
    cells(
        "Range(\"A1\").Value = 1\nColumns(1).Insert\nRange(\"A1\").Value = Range(\"B1\").Value",
        "",
        Variant::Integer(1),
        Variant::Integer(1),
    );
    cells(
        "Range(\"A1:B2\").Value = 3\nRange(\"A1:B2\").Sort Key1:=Range(\"A1\"), Order1:=xlDescending",
        "",
        Variant::Integer(3),
        Variant::Integer(3),
    );
    cells(
        "With Range(\"A1\")\n.NumberFormat = \"0.00\"\n.Value = 3\nEnd With",
        "",
        Variant::Integer(3),
        Variant::Empty,
    );
    cells(
        "With ActiveSheet\n.Name = \"Renamed\"\n.Range(\"A1\").Value = .Name\nEnd With",
        "",
        Variant::Str("Renamed".into()),
        Variant::Empty,
    );
    cells(
        "With Range(\"A1:B2\")\n.Value = 1\n.Font.Bold = True\n.Interior.Color = 255\n.Formula = \"=1+1\"\nEnd With",
        "",
        Variant::Integer(2),
        Variant::Integer(2),
    );
    cells(
        "Rows(2).Delete\nColumns(\"B\").Delete",
        "",
        Variant::Empty,
        Variant::Empty,
    );
    cells("ActiveSheet.Calculate", "", Variant::Empty, Variant::Empty);
}

#[test]
fn procedure_argument_errors() {
    fails(
        "Function F(a, b)\nF = a + b\nEnd Function\nSub T()\nRange(\"A1\").Value = F(1)\nEnd Sub",
        "",
        "'f' expects 2 argument(s), got 1",
    );
    fails(
        "Function F(a, Optional b)\nF = 1\nEnd Function\nSub T()\nx = F()\nEnd Sub",
        "",
        "'f' expects 1..2 argument(s), got 0",
    );
    fails(
        "Function F(a)\nF = a\nEnd Function\nSub T()\nx = F(1, 2, 3)\nEnd Sub",
        "",
        "'f' expects 1 argument(s), got 3",
    );
    fails(
        "Sub S(ByRef o As Object)\nEnd Sub\nSub T()\nS 5\nEnd Sub",
        "",
        "must be an object variable",
    );
    fails(
        "Function G(ByRef x As Collection)\nG = x.Count\nEnd Function\nSub T()\nx = G(3)\nEnd Sub",
        "",
        "must be an object variable",
    );
    fails(
        "Sub Bump(ByRef v)\nv = v + 1\nEnd Sub\nSub T()\nDim a(3)\nBump a(7)\nEnd Sub",
        "",
        "Subscript out of range",
    );
}

#[test]
fn explicit_byref_arguments() {
    // An expression passed to an explicit ByRef parameter is rejected
    // rather than silently becoming ByVal (see
    // `explicit_byref_expression_is_rejected_instead_of_becoming_byval`).
    fails(
        "Function G(ByRef x)\nG = x\nEnd Function\nSub T()\nx = G(1 + 2)\nEnd Sub",
        "",
        "ByRef argument 1 of 'g'",
    );
    fails(
        "Sub Bump(ByRef v)\nEnd Sub\nSub T()\nx = 5\nBump x * 1\nEnd Sub",
        "",
        "ByRef argument 1 of 'bump'",
    );
    cells(
        "Sub Bump(ByRef v)\nv = v + 1\nEnd Sub\nSub T()\nDim a(3)\nBump a(1)\nBump a(1)\n\
         Range(\"A1\").Value = a(1)\nDim m(1, 1)\nBump m(1, 1)\nRange(\"B1\").Value = m(1, 1)\nEnd Sub",
        "",
        Variant::Integer(2),
        Variant::Integer(1),
    );
    cells(
        "Function G(ByRef x)\nx = x + 1\nG = x\nEnd Function\nSub T()\ny = 1\n\
         Range(\"A1\").Value = G(y) + y\nRange(\"B1\").Value = y\nEnd Sub",
        "",
        Variant::Integer(4),
        Variant::Integer(2),
    );
}

#[test]
fn class_member_errors() {
    let twice = "Public Function Twice(n)\nTwice = n * 2\nEnd Function";
    fails(
        "Dim t As New Thing\nx = t.Twice()",
        twice,
        "'twice' expects at least 1 argument(s), got 0",
    );
    fails("Dim t As New Thing\nx = t.Twice(1, 2)", twice, "got 2");
    let present = "Public Sub Present()\nEnd Sub";
    fails(
        "Dim t As New Thing\nt.Missing 1",
        present,
        "'Get missing' not found",
    );
    fails(
        "Dim t As New Thing\nx = t.Missing(1)",
        present,
        "'Get missing' not found",
    );
    fails(
        "Dim t As New Thing\nWith t\n.Field = 5\nRange(\"A1\").Value = .Field\n.Nope = 1\nEnd With",
        "Public Field As Long",
        "Class member 'nope' not found",
    );
    fails(
        "Dim t As New Thing\nSet t.Child = Nothing\nSet t.Nope = Nothing",
        "Public Property Set Child(v As Object)\nEnd Property",
        "Class member 'nope' not found",
    );
    fails(
        "Dim t As New Thing\nt.Item = 3",
        "Public Property Let Item(i, v)\nEnd Property",
        "Property Let 'item': missing argument 'i'",
    );
    fails(
        "Dim t As New Thing\nRange(\"A1\").Value = t.Child",
        "Private m As Object\nPublic Property Get Child() As Object\nSet Child = m\nEnd Property",
        "Object Property Get 'child' requires Set",
    );
}

#[test]
fn class_properties_get_let_and_set() {
    cells(
        "Dim t As New Thing\nt.Size = 4\nRange(\"A1\").Value = t.Size\nRange(\"B1\").Value = t.Item(2)",
        "Private m As Long\nPublic Property Get Size() As Long\nSize = m\nEnd Property\n\
         Public Property Let Size(v As Long)\nm = v\nEnd Property\n\
         Public Property Get Item(i) As Long\nItem = m * i\nEnd Property",
        Variant::Integer(4),
        Variant::Integer(8),
    );
    cells(
        "Dim t As New Thing\nSet t.Child = New Collection\nSet c = t.Child\nc.Add 5\n\
         Range(\"A1\").Value = c.Count\nRange(\"B1\").Value = c(1)",
        "Private m As Object\nPublic Property Get Child() As Object\nSet Child = m\nEnd Property\n\
         Public Property Set Child(v As Object)\nSet m = v\nEnd Property",
        Variant::Integer(1),
        Variant::Integer(5),
    );
}

#[test]
fn object_variables_for_workbooks_sheets_and_ranges() {
    cells(
        "Set wb = ThisWorkbook\nSet ws = wb.Worksheets(\"Sheet1\")\nws.Range(\"A1\").Value = 1\n\
         Set w2 = wb.Sheets(1)\nRange(\"B1\").Value = w2.Index",
        "",
        Variant::Integer(1),
        Variant::Integer(1),
    );
    fails(
        "Set wb = ThisWorkbook\nSet ws = wb.Worksheets(\"Nope\")",
        "",
        "Sheet 'Nope' not found",
    );
    fails(
        "Set ws = ActiveSheet\nx = ws.Bogus",
        "",
        "Worksheet property 'bogus' is not implemented",
    );
    fails(
        "Set ws = ActiveSheet\nws.Bogus",
        "",
        "Worksheet method 'bogus' is not implemented",
    );
    fails(
        "Set ws = ActiveSheet\nws.Bogus = 1",
        "",
        "Worksheet property 'bogus' is not writable",
    );
    fails(
        "Set n = Nothing\nx = n.Value",
        "",
        "Object variable or With block variable not set",
    );
    fails(
        "Set n = Nothing\nn.Value = 1",
        "",
        "Object variable or With block variable not set",
    );
    fails(
        "Set n = Nothing\nn.Clear",
        "",
        "Object variable or With block variable not set",
    );
    cells(
        "Set r = Range(\"A1:B2\")\nRange(\"A1\").Value = r.Address(False, False)\n\
         Range(\"B1\").Value = r.Address(External:=True)",
        "",
        Variant::Str("A1:B2".into()),
        Variant::Str("'sheet1'!$A$1:$B$2".into()),
    );
    cells(
        "Set r = Range(\"A1\")\nr.Formula = \"=1+2\"\nRange(\"B1\").Value = r.HasFormula",
        "",
        Variant::Integer(3),
        Variant::Boolean(true),
    );
    cells(
        "Set r = Range(\"A1\")\nRange(\"A1\").Value = r.Offset(1, 1).Address\nRange(\"B1\").Value = r.Resize(2, 3).Address",
        "",
        Variant::Str("$B$2".into()),
        Variant::Str("$A$1:$C$2".into()),
    );
    cells(
        "Set r = Range(\"A1:A3\")\nSet x = Intersect(r, Range(\"A2:C2\"))\nRange(\"A1\").Value = x.Address\n\
         Set u = Union(r, Range(\"C1\"))\nRange(\"B1\").Value = u.Areas.Count",
        "",
        Variant::Str("$A$2".into()),
        Variant::Integer(2),
    );
    cells(
        "Range(\"A1\").Value = 1\nRange(\"A5\").Value = 1\nSet r = Range(\"A1\")\n\
         Range(\"A1\").Value = r.End(xlDown).Row\nRange(\"B1\").Value = Range(\"A5\").End(xlUp).Row",
        "",
        Variant::Integer(5),
        Variant::Integer(1),
    );
    cells(
        "Range(\"C1\").Value = 1\nRange(\"E1\").Value = 1\nRange(\"A1\").Value = Range(\"E1\").End(xlToLeft).Column\n\
         Range(\"B1\").Value = Range(\"C1\").End(xlToRight).Column",
        "",
        Variant::Integer(3),
        Variant::Integer(5),
    );
    cells(
        "Set s = Worksheets.Add(Before:=Worksheets(1))\ns.Name = \"First\"\nRange(\"A1\").Value = Worksheets(1).Name",
        "",
        Variant::Str("First".into()),
        Variant::Empty,
    );
    cells(
        "Set t = Worksheets.Add(After:=Worksheets(1), Count:=1)\nRange(\"A1\").Value = Worksheets.Count",
        "",
        Variant::Integer(2),
        Variant::Empty,
    );
    fails("Set s = Worksheets.Add(5)", "", "expected a Range");
    cells(
        "Set ws = Worksheets.Add\nws.Delete\nRange(\"A1\").Value = Worksheets.Count",
        "",
        Variant::Integer(1),
        Variant::Empty,
    );
    cells(
        "Set ws = ActiveSheet\nws.Activate\nws.Select\nws.Range(\"A1\").Value = 1\n\
         Range(\"B1\").Value = ws.UsedRange.Address",
        "",
        Variant::Integer(1),
        Variant::Str("$A$1".into()),
    );
}

#[test]
fn statements_with_computed_range_addresses() {
    // Each address is built at run time, so the parser leaves a slot that
    // the VM fills before running the statement.
    let prelude = "c = \"A\"\nn = 1\nRange(c & n).Value = 1\nRange(c & n + 1).Value = 2\nRange(c & n + 2).Value = 3\n";
    let run_with = |body: &str| run(&format!("{prelude}{body}"), "");
    for body in [
        "Range(c & n + 1).Delete Shift:=xlUp",
        "Range(c & n + 1).Insert Shift:=xlDown",
        "Range(c & n & \":\" & c & n + 2).Sort Key1:=Range(c & n), Order1:=xlDescending",
        "Range(c & n & \":\" & c & n + 2).AutoFilter Field:=1, Criteria1:=\">1\"",
        "Range(c & n & \":\" & c & n + 2).Name = \"Computed\"",
        "Range(c & n & \":\" & c & n + 2).Copy Destination:=Range(\"B\" & n)",
        "Range(c & n).Copy\nRange(\"C\" & n).PasteSpecial",
        "Range(c & n).Offset(0, 3).Value = 9",
        "Set u = Union(Range(c & n), Range(\"B\" & n))\nx = u.Areas.Count",
        "Set i = Intersect(Range(c & n & \":B9\"), Range(\"A1:\" & c & n + 1))\ni.Value = 5",
        "x = Range(c & n & \":\" & c & n + 2).SpecialCells(xlCellTypeConstants).Count",
        "x = Union(Range(c & n), Range(\"C\" & n)).Areas(2).Address",
        "With Range(c & n)\n.Value = 7\nEnd With",
        "Set r = Range(c & n)\nr.Value = 8",
        "x = Range(c & n).Offset(1, 0).Value",
    ] {
        let result = run_with(body);
        assert!(result.is_ok(), "{body}: {:?}", result.err());
    }
    let vm =
        run_with("Range(c & n & \":\" & c & n + 2).Copy Destination:=Range(\"B\" & n)").unwrap();
    assert_eq!(vm.get_cell(3, 2), Variant::Integer(3));
    let vm = run_with("Range(c & n + 1).Delete Shift:=xlUp").unwrap();
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(3));
}

#[test]
fn excel_constants_in_statement_arguments_ignore_case() {
    // `xlCalculationAutomatic`, `xlDescending` and `xlYes` are matched
    // whatever their casing (they were once compared case-sensitively).
    let vm = run("Application.Calculation = xlCalculationManual", "").unwrap();
    assert_eq!(vm.calc_mode, CalculationMode::Manual);
    let vm = run(
        "Application.Calculation = xlCalculationManual\nApplication.Calculation = xlCalculationAutomatic",
        "",
    )
    .unwrap();
    assert_eq!(vm.calc_mode, CalculationMode::Automatic);
    let vm = run(
        "Range(\"A1\").Value = \"Head\"\nRange(\"A2\").Value = 1\nRange(\"A3\").Value = 3\nRange(\"A4\").Value = 2\n\
         Range(\"A1:A4\").Sort Key1:=Range(\"A1\"), Order1:=xlDescending, Header:=xlYes",
        "",
    )
    .unwrap();
    let column: Vec<_> = (1..=4).map(|r| vm.get_cell(r, 1)).collect();
    assert_eq!(
        column,
        [
            Variant::Str("Head".into()),
            Variant::Integer(3),
            Variant::Integer(2),
            Variant::Integer(1)
        ]
    );
}

#[track_caller]
fn says(main: &str, expected: &[&str]) {
    let mut vm = run(main, "").unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(vm.take_messages(), expected, "{main}");
}

#[test]
fn range_formatting_reads_writes_and_limits() {
    says(
        "Columns(\"A:B\").Font.Bold = True\nMsgBox Range(\"A5\").Font.Bold\n\
         Rows(2).Interior.Color = 255\nMsgBox Range(\"C2\").Interior.Color",
        &["True", "255"],
    );
    says(
        "Range(\"A1\").Font.Bold = True\nMsgBox IsNull(Range(\"A1:B1\").Font.Bold)\n\
         Range(\"A1\").Font.Size = 14\nMsgBox IsNull(Range(\"A1:B1\").Font.Size)",
        &["True", "True"],
    );
    says(
        "Rows(\"1:2\").RowHeight = 30\nMsgBox Rows(1).RowHeight\nRange(\"A1\").RowHeight = 12\n\
         MsgBox IsNull(Range(\"A1:A2\").RowHeight)\nColumns(1).ColumnWidth = 20\n\
         MsgBox IsNull(Range(\"A1:B1\").ColumnWidth)",
        &["30", "True", "True"],
    );
    says(
        "Columns(\"B:C\").Hidden = True\nMsgBox Columns(2).Hidden\n\
         MsgBox IsNull(Range(\"A1:B1\").EntireColumn.Hidden)\nRows(3).Hidden = True\n\
         MsgBox Range(\"A3\").EntireRow.Hidden",
        &["True", "True", "True"],
    );
    says(
        "Range(\"A1\").VerticalAlignment = xlCenter\nMsgBox Range(\"A1\").VerticalAlignment\n\
         Range(\"A1\").HorizontalAlignment = xlRight\nMsgBox Range(\"A1\").HorizontalAlignment",
        &["-4108", "-4152"],
    );
    says(
        "Range(\"A1\").Font.Strikethrough = True\nRange(\"A1\").Font.Name = \"Arial\"\n\
         MsgBox Range(\"A1\").Font.Name & Range(\"A1\").Font.Strikethrough\n\
         Range(\"A1\").Font.Italic = True\nMsgBox Range(\"A1\").Font.Italic\n\
         Range(\"A1\").Font.Color = vbRed\nMsgBox Range(\"A1\").Font.Color\nMsgBox Range(\"A1\").WrapText",
        &["ArialTrue", "True", "255", "False"],
    );
    fails("Rows(1).RowHeight = 500", "", "outside 0..409");
    fails(
        "Range(\"A1\").Font.Size = -3",
        "",
        "Unable to set the Size property",
    );
    fails(
        "Range(\"A1\").Interior.Color = -5",
        "",
        "Invalid color value",
    );
    fails(
        "Range(\"A1\").Interior.Color = 99999999",
        "",
        "Invalid color value",
    );
    fails(
        "x = Range(\"A1\").Interior.Pattern",
        "",
        "is not implemented",
    );
}

#[test]
fn scientific_notation_literals() {
    says(
        "MsgBox 1E+3\nMsgBox 1.5E-2 * 100\nMsgBox 2e3 + 1\nMsgBox 3E0",
        &["1000", "1.5", "2001", "3"],
    );
    let err = crate::parser::parse("Sub T()\nx = 1E999\nEnd Sub\n").unwrap_err();
    assert!(err.to_string().contains("Overflow"), "{err}");
    // An identifier that merely starts with E after a number stays an error.
    assert!(crate::parser::parse("Sub T()\nx = 1Ex\nEnd Sub\n").is_err());
}

#[test]
fn worksheet_function_argument_shapes() {
    says(
        "Dim a(2)\na(0) = 1: a(1) = 2: a(2) = 3\nMsgBox WorksheetFunction.Sum(a)\n\
         MsgBox WorksheetFunction.Max(Array(1, Empty, 3))\n\
         MsgBox WorksheetFunction.Sum(DateSerial(2020, 1, 1), 1)\nMsgBox WorksheetFunction.Sum(Null)\n\
         Set r = Range(\"A1:A2\")\nr.Value = 2\nMsgBox WorksheetFunction.Sum(r)\n\
         MsgBox Application.Sum(Range(\"A1:A2\"))",
        &["6", "3", "43832", "0", "4", "4"],
    );
    says(
        "Worksheets.Add\nSheets(1).Range(\"A1\").Value = 1\n\
         MsgBox WorksheetFunction.Sum(Sheets(1).Range(\"A1\"), Sheets(2).Range(\"A1\"))",
        &["1"],
    );
    fails(
        "MsgBox WorksheetFunction.Sum(1 / 0)",
        "",
        "Division by zero",
    );
    fails(
        "MsgBox WorksheetFunction.Round(2.345, )",
        "",
        "omitted argument",
    );
}

#[test]
fn out_of_range_dates_and_repeat_counts_raise_instead_of_panicking() {
    says(
        "On Error Resume Next\n\
         x = Space(1E+300): MsgBox Err.Description: Err.Clear\n\
         x = String(3E+9, \"a\"): MsgBox Err.Description: Err.Clear\n\
         x = String(1E+9, \"a\"): MsgBox Err.Description: Err.Clear\n\
         x = Day(1E+300): MsgBox Err.Description: Err.Clear\n\
         x = Year(-700000): MsgBox Err.Description: Err.Clear\n\
         MsgBox Year(2958465) & \" \" & Year(-657434) & \" \" & Len(Space(3))",
        &[
            "Overflow",
            "Overflow",
            "Out of memory",
            "Overflow",
            "Overflow",
            "9999 100 3",
        ],
    );
}

const OBJECT_FUNCS: &str = "Function Build(ParamArray items()) As Collection
    Dim c As New Collection
    Dim v
    For Each v In items
        c.Add v
    Next
    Set Build = c
End Function

Function Pick(Optional a As Long = 7, Optional b, Optional c As Collection) As Collection
    Dim r As New Collection
    r.Add a
    r.Add IsMissing(b)
    r.Add (c Is Nothing)
    Set Pick = r
End Function

Function Need(x As Long) As Collection
    Set Need = New Collection
    Need.Add x
End Function
";

const THING_OBJECT_METHODS: &str = "Public Function Build(ParamArray items()) As Collection
    Dim c As New Collection
    Dim v
    For Each v In items
        c.Add v
    Next
    Set Build = c
End Function

Public Function Pick(Optional a As Long = 7, Optional b, Optional c As Collection) As Collection
    Dim r As New Collection
    r.Add a
    r.Add IsMissing(b)
    r.Add (c Is Nothing)
    Set Pick = r
End Function

Public Function Need(x As Long) As Collection
    Set Need = New Collection
    Need.Add x
End Function

Public Function Echo() As Thing
    Set Echo = Me
End Function
";

#[test]
fn object_returning_functions_bind_optional_and_param_array_arguments() {
    let body = "Dim c As Collection
    Set c = Build(1, \"a\", 3)
    MsgBox c.Count & \" \" & c(2)
    Set c = Build()
    MsgBox c.Count
    Set c = Pick()
    MsgBox c(1) & \" \" & c(2) & \" \" & c(3)
    Set c = Pick(, 5)
    MsgBox c(1) & \" \" & c(2)
    Set c = Pick(b:=1, a:=2)
    MsgBox c(1) & \" \" & c(2)
    Set c = Pick(1, 2, Build(9))
    MsgBox c(3)
    On Error Resume Next
    Set c = Need()
    MsgBox \"E1 \" & Err.Description: Err.Clear
    Set c = Need(1, 2)
    MsgBox \"E2 \" & Err.Description: Err.Clear
    Set c = Pick(zz:=1)
    MsgBox \"E3 \" & Err.Description: Err.Clear";
    let expected = [
        "3 a",
        "0",
        "7 True True",
        "7 False",
        "2 False",
        "False",
        "E1 'need' expects at least 1 argument(s), got 0",
        "E2 'need' expects at least 1 argument(s), got 2",
        "E3 unknown named argument 'zz'",
    ];
    let program = format!("{OBJECT_FUNCS}\nSub T()\n{body}\nEnd Sub\n");
    let mut vm = run(&program, "").unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(vm.take_messages(), expected);

    let class_body = body
        .replace("Build(", "t.Build(")
        .replace("Pick(", "t.Pick(")
        .replace("Need(", "t.Need(")
        .replace("t.Pick(1, 2, t.Build(9))", "t.Pick(1, 2, k)")
        .replace("Dim c As Collection", "Dim c As Collection\n    Dim k As New Collection\n    Dim t As New Thing\n    Dim u As Thing\n    Set u = t.Echo()\n    MsgBox (u Is t)");
    let program = format!("Sub T()\n{class_body}\nEnd Sub\n");
    let mut vm = run(&program, THING_OBJECT_METHODS).unwrap_or_else(|e| panic!("{e}"));
    let mut class_expected = vec!["True"];
    class_expected.extend(&expected[..8]);
    class_expected.push("E3 Function 'pick': unknown named argument 'zz'");
    assert_eq!(vm.take_messages(), class_expected);
}

#[test]
fn is_compares_object_identity() {
    says(
        "Dim a As Collection, b As Collection, c As Collection
Set a = New Collection
Set b = a
Set c = New Collection
MsgBox (a Is b) & \" \" & (a Is c)
If a Is b Then MsgBox \"same\"
If Not a Is c Then MsgBox \"differ\"
Select Case 3
Case Is > 2
MsgBox \"case\"
End Select",
        &["True False", "same", "differ", "case"],
    );
}

#[test]
fn worksheet_function_criteria_match_the_formula_engine() {
    says(
        "For i = 1 To 5
Cells(i, 1).Value = i
Cells(i, 2).Value = Chr(96 + i)
Next
MsgBox WorksheetFunction.CountIf(Range(\"A1:A5\"), \"=3\") & \" \" & _
    WorksheetFunction.CountIf(Range(\"B1:B5\"), \">b\") & \" \" & _
    WorksheetFunction.CountIf(Range(\"B1:B5\"), \"?\") & \" \" & _
    WorksheetFunction.SumIf(Range(\"B1:B5\"), \"<c\", Range(\"A1:A5\"))",
        &["1 3 5 3"],
    );
}

#[test]
fn workbook_qualified_reads_need_the_loaded_workbook() {
    let dir = std::env::temp_dir().join(format!("elixcee-wbq-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("Book.xlsx");
    let path = path.to_str().unwrap();
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(5)).unwrap();
    vm.set_cell_value(2, 2, Variant::Integer(7)).unwrap();
    crate::save_workbook(&vm, path).unwrap();

    let source = "Sub T()
MsgBox Workbooks(1).Worksheets(\"Sheet1\").Range(\"A1\").Value
MsgBox Workbooks(\"book.xlsx\").Sheets(1).Cells(2, 2).Value
MsgBox Workbooks(1).Name
x = Workbooks(1).Worksheets(\"Sheet1\").Range(\"A1\").Value + 1
MsgBox x
On Error Resume Next
y = Workbooks(\"Other.xlsx\").Worksheets(1).Range(\"A1\").Value
MsgBox \"E \" & Err.Description: Err.Clear
y = Workbooks(2).Name
MsgBox \"E \" & Err.Description
End Sub
";
    let program = parser::parse(source).unwrap();
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    vm.load_workbook_file(path).unwrap();
    vm.run_sub(&program, "T").unwrap();
    assert_eq!(
        vm.take_messages(),
        [
            "5",
            "7",
            "Book.xlsx",
            "6",
            "E Workbook 'Other.xlsx' not found",
            "E Workbook '2' not found"
        ]
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn class_methods_bind_optional_and_param_array_arguments() {
    let class = "Public Function Total(ParamArray xs()) As Double
    Dim v
    For Each v In xs
        Total = Total + v
    Next
End Function

Public Function Describe(Optional a As Long = 4, Optional b, Optional ByRef c As Long) As String
    c = c + 1
    Describe = a & \"/\" & IsMissing(b) & \"/\" & c
End Function

Public Sub Bump(ParamArray xs())
    Dim v
    For Each v In xs
        Range(\"A1\").Value = Range(\"A1\").Value + v
    Next
End Sub

Public Sub Need(x As Long)
End Sub
";
    let body = "Dim t As New Thing
Dim n As Long
MsgBox t.Total(1, 2, 3.5) & \" \" & t.Total()
MsgBox t.Describe() & \" \" & t.Describe(, 9) & \" \" & t.Describe(b:=1, a:=2)
n = 5
MsgBox t.Describe(1, 2, n) & \" \" & n
t.Bump 1, 2, 3
MsgBox Range(\"A1\").Value
On Error Resume Next
x = t.Describe(1, 2, 3, 4)
MsgBox \"E1 \" & Err.Description: Err.Clear
t.Need
MsgBox \"E2 \" & Err.Description: Err.Clear
x = t.Describe(zz:=1)
MsgBox \"E3 \" & Err.Description";
    let mut vm = run(body, class).unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(
        vm.take_messages(),
        [
            "6.5 0",
            "4/True/1 4/False/1 2/False/1",
            "1/False/6 6",
            "6",
            "E1 'describe' expects at least 0 argument(s), got 4",
            "E2 'need' expects 1 argument(s), got 0",
            "E3 Function 'describe': unknown named argument 'zz'",
        ]
    );
}

#[test]
fn optional_may_precede_byval_and_byref() {
    let program =
        "Function D(Optional ByVal a As Long = 4, Optional b, Optional ByRef c As Long) As String
    c = c + 1
    D = a & \"/\" & IsMissing(b) & \"/\" & c
End Function

Function Total(ParamArray xs()) As Double
    Dim v
    For Each v In xs
        Total = Total + v
    Next
End Function

Function Unset() As Long
End Function

Sub Greet(Optional ByVal who As String = \"you\")
    MsgBox \"hi \" & who
End Sub

Sub T()
    Dim n As Long
    n = 5
    MsgBox D() & \" \" & D(1, 2, n) & \" \" & n
    MsgBox Total(1, 2.5) & \" \" & Total() & \" \" & Unset()
    Greet
    Greet who:=\"Ann\"
End Sub
";
    let mut vm = run(program, "").unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(
        vm.take_messages(),
        ["4/True/1 1/False/6 6", "3.5 0 0", "hi you", "hi Ann"]
    );
}

#[test]
fn worksheet_functions_take_arrays_and_union_rejects_non_ranges() {
    let body = "On Error Resume Next
MsgBox WorksheetFunction.Sum(Array(1, 2.5, \"\"))
MsgBox WorksheetFunction.Max(Array(3, 9, 4)) & \" \" & Application.Min(Array(3, 9, 4))
Dim a(1 To 2, 1 To 3)
a(1, 1) = 1: a(1, 2) = 2: a(1, 3) = 3: a(2, 1) = 10
MsgBox Application.Sum(a) & \" \" & Application.Index(a, 2, 1)
x = Application.Sum(Array(Array(1), 2))
MsgBox Err.Description: Err.Clear
Dim b(1 To 2, 1 To 2, 1 To 2)
x = Application.Sum(b)
MsgBox Err.Description: Err.Clear
Dim c As New Collection
Dim d As New Scripting.Dictionary
Dim t As New Thing
Set u = Union(c, Range(\"A1\"))
MsgBox Err.Description: Err.Clear
Set u = Union(d, Range(\"A1\"))
MsgBox Err.Description: Err.Clear
Set u = Union(t, Range(\"A1\"))
MsgBox Err.Description: Err.Clear
Set u = Union(ActiveSheet, Range(\"A1\"))
MsgBox Err.Description: Err.Clear
Set u = Union(ThisWorkbook, Range(\"A1\"))
MsgBox Err.Description: Err.Clear
Dim n As Range
Set u = Union(n, Range(\"A1\"))
MsgBox Err.Description: Err.Clear";
    let mut vm = run(body, "Public X As Long").unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(
        vm.take_messages(),
        [
            "3.5",
            "9 3",
            "16 10",
            "worksheet function argument: nested arrays are not supported",
            "worksheet function argument: arrays of more than two dimensions are not supported",
            "Union: expected a Range object, got a Collection reference",
            "Union: expected a Range object, got a Dictionary reference",
            "Union: expected a Range object, got a class-module reference",
            "Union: expected a Range object, got a Worksheet reference",
            "Union: expected a Range object, got a Workbook reference",
            "Object variable or With block variable not set",
        ]
    );
}

#[test]
fn range_expressions_and_built_in_objects_pass_as_object_arguments() {
    let program = "Function F(Optional ws As Worksheet, Optional n As Long = 2) As String
    F = (ws Is Nothing) & \" \" & n
End Function

Function G(r As Range, ByRef x As Long) As Long
    x = x + 1
    G = x
End Function

Function H(r As Range, ParamArray xs()) As Long
    H = UBound(xs) + 1
End Function

Sub S(r As Range, Optional ws As Worksheet)
    MsgBox r.Address & \" \" & (ws Is Nothing)
End Sub

Sub T()
    Dim arr(1 To 2) As Long
    Dim k As Long
    Dim r As Range
    Set r = Range(\"A1\")
    MsgBox F() & \" | \" & F(ActiveSheet) & \" | \" & F(, 5)
    MsgBox G(Range(\"A1\"), k) & \" \" & k & \" \" & G(r, arr(2)) & \" \" & arr(2)
    MsgBox H(r, 1, 2, 3)
    S Range(\"B2\")
    Call S(Cells(1, 3), ActiveSheet)
    S Range(\"A1:B2\"), Worksheets(1)
    Dim t As New Thing
    t.Take Range(\"C3\")
    MsgBox t.Addr(ActiveSheet.Range(\"D4\"))
    On Error Resume Next
    MsgBox G(r, 1 + 2)
    MsgBox Err.Description
End Sub
";
    let class = "Public Sub Take(r As Range)
    MsgBox \"took \" & r.Address
End Sub
Public Function Addr(r As Range) As String
    Addr = r.Address
End Function";
    let mut vm = run(program, class).unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(
        vm.take_messages(),
        [
            "True 2 | False 2 | True 5",
            "1 1 1 1",
            "3",
            "$B$2 True",
            "$C$1 False",
            "$A$1:$B$2 False",
            "took $C$3",
            "$D$4",
            "ByRef argument 2 of 'g' must be a scalar variable or array element",
        ]
    );
}

#[test]
fn a_class_module_is_not_an_entry_point() {
    let program = parser::parse(
        "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = \"Widget\"\n\
         Public X As Long\nPublic Sub Go()\nX = 1\nEnd Sub\nPublic Function Twice() As Long\n\
         Twice = 2\nEnd Function\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    assert_eq!(
        vm.run_sub(&program, "Go"),
        Err("Sub 'Go' not found".to_string())
    );
}

#[test]
fn row_and_column_without_arguments_name_the_formula_cell() {
    let body = "Range(\"A1:B2\").Formula = \"=ROW()*10+COLUMN()\"
Range(\"D3\").Formula = \"=ROW()\"
Worksheets.Add.Name = \"Two\"
Worksheets(\"Two\").Range(\"B5\").Formula = \"=ROW()*100+COLUMN()+0*Sheet1!A1\"
Worksheets(\"Two\").Range(\"C7:C8\").Formula = \"=ROW(A5)+COLUMN(D1)+0*Sheet1!A1\"";
    let mut vm = run(body, "").unwrap_or_else(|e| panic!("{e}"));
    vm.recalculate_all_with_spills().unwrap();
    let first = vm.get_sheet_cells("sheet1").unwrap();
    let value = |cells: &crate::CellMap, at| cells.get(&at).map(|cell| cell.value.clone());
    assert_eq!(value(first, (1, 1)), Some(Variant::Integer(11)));
    assert_eq!(value(first, (1, 2)), Some(Variant::Integer(12)));
    assert_eq!(value(first, (2, 1)), Some(Variant::Integer(21)));
    assert_eq!(value(first, (2, 2)), Some(Variant::Integer(22)));
    assert_eq!(value(first, (3, 4)), Some(Variant::Integer(3)));
    let two = vm.get_sheet_cells("two").unwrap();
    assert_eq!(value(two, (5, 2)), Some(Variant::Integer(502)));
    assert_eq!(value(two, (7, 3)), Some(Variant::Integer(9)));
    // Relative references move with each cell: C8 reads `ROW(A6)`.
    assert_eq!(value(two, (8, 3)), Some(Variant::Integer(10)));
}

#[test]
fn omitted_object_arguments_and_non_sheet_qualifiers() {
    let program = "Sub S(Optional a As Range, Optional ws As Worksheet)
    MsgBox (a Is Nothing) & \" \" & (ws Is Nothing)
End Sub

Sub R(a As Range, Optional ws As Worksheet)
End Sub

Sub T()
    S , ActiveSheet
    S
    On Error Resume Next
    R , ActiveSheet
    MsgBox Err.Description: Err.Clear
    Dim c As New Collection
    Dim d As New Scripting.Dictionary
    Dim wb As Workbook
    Set wb = ThisWorkbook
    x = c.Range(\"A1\").Value
    MsgBox Err.Description: Err.Clear
    x = d.Cells(1, 1).Value
    MsgBox Err.Description: Err.Clear
    x = wb.Range(\"A1\").Value
    MsgBox Err.Description: Err.Clear
End Sub
";
    let mut vm = run(program, "").unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(
        vm.take_messages(),
        [
            "True False",
            "True True",
            "missing required argument 1 of 'r'",
            "'c' is a Collection object, not a Worksheet",
            "'d' is a Dictionary object, not a Worksheet",
            "'wb' is a Workbook object \u{2014} use 'wb.Worksheets(name)', not '.Range(...)'/'.Cells(...)' directly",
        ]
    );
}

#[test]
fn ranges_held_in_class_fields_read_through() {
    let class = "Public Child As Range
Public N As Long
Public Property Get Sheet() As Worksheet
    Set Sheet = ActiveSheet
End Property";
    let body = "Dim t As New Thing
Range(\"B3\").Value = 7
With t
    Set .Child = Range(\"B3\")
End With
MsgBox t.Child.Address & \" \" & t.Child.Value & \" \" & t.Child.Rows.Count
Set t.Child = Range(\"A1:C4\")
MsgBox t.Child.Columns.Count & \" \" & t.Sheet.Name
t.N = 3
MsgBox t.N";
    let mut vm = run(body, class).unwrap_or_else(|e| panic!("{e}"));
    assert_eq!(vm.take_messages(), ["$B$3 7 1", "3 sheet1", "3"]);
}

#[test]
fn every_built_in_constant_evaluates_to_its_value() {
    let constants: &[(&str, Variant)] = &[
        ("xlcalculationmanual", Variant::Integer(-4135)),
        ("xlcalculationautomatic", Variant::Integer(-4105)),
        ("xlcalculationsemiautomatic", Variant::Integer(2)),
        ("xlcelltypeallformatconditions", Variant::Integer(-4172)),
        ("xlcelltypesameformatconditions", Variant::Integer(-4173)),
        ("xlcelltypeallvalidation", Variant::Integer(-4174)),
        ("xlcelltypesamevalidation", Variant::Integer(-4175)),
        ("xlcelltypecomments", Variant::Integer(-4144)),
        ("xlcelltypeformulas", Variant::Integer(-4123)),
        ("xlcelltypeconstants", Variant::Integer(2)),
        ("xlcelltypeblanks", Variant::Integer(4)),
        ("xlcelltypelastcell", Variant::Integer(11)),
        ("xlcelltypevisible", Variant::Integer(12)),
        ("xlnumbers", Variant::Integer(1)),
        ("xltextvalues", Variant::Integer(2)),
        ("xllogical", Variant::Integer(4)),
        ("xlerrors", Variant::Integer(16)),
        ("xlsheetvisible", Variant::Integer(-1)),
        ("xlsheethidden", Variant::Integer(0)),
        ("xlsheetveryhidden", Variant::Integer(2)),
        ("xlwhole", Variant::Integer(1)),
        ("xlpart", Variant::Integer(2)),
        ("xlbyrows", Variant::Integer(1)),
        ("xlbycolumns", Variant::Integer(2)),
        ("xlnext", Variant::Integer(1)),
        ("xlprevious", Variant::Integer(2)),
        ("xlvalues", Variant::Integer(-4163)),
        ("xlformulas", Variant::Integer(-4123)),
        ("xlup", Variant::Integer(-4162)),
        ("xldown", Variant::Integer(-4121)),
        ("xltoleft", Variant::Integer(-4159)),
        ("xltoright", Variant::Integer(-4161)),
        ("xlshiftup", Variant::Integer(-4162)),
        ("xlshiftdown", Variant::Integer(-4121)),
        ("xlshifttoleft", Variant::Integer(-4159)),
        ("xlshifttoright", Variant::Integer(-4161)),
        ("xlvalidateinputonly", Variant::Integer(0)),
        ("xlvalidatewholenumber", Variant::Integer(1)),
        ("xlvalidatedecimal", Variant::Integer(2)),
        ("xlvalidatelist", Variant::Integer(3)),
        ("xlvalidatedate", Variant::Integer(4)),
        ("xlvalidatetime", Variant::Integer(5)),
        ("xlvalidatetextlength", Variant::Integer(6)),
        ("xlvalidatecustom", Variant::Integer(7)),
        ("xlvalidalertstop", Variant::Integer(1)),
        ("xlvalidalertwarning", Variant::Integer(2)),
        ("xlvalidalertinformation", Variant::Integer(3)),
        ("xlbetween", Variant::Integer(1)),
        ("xlnotbetween", Variant::Integer(2)),
        ("xlequal", Variant::Integer(3)),
        ("xlnotequal", Variant::Integer(4)),
        ("xlgreater", Variant::Integer(5)),
        ("xlless", Variant::Integer(6)),
        ("xlgreaterequal", Variant::Integer(7)),
        ("xllessequal", Variant::Integer(8)),
        ("xlcellvalue", Variant::Integer(1)),
        ("xlexpression", Variant::Integer(2)),
        ("xltextstring", Variant::Integer(9)),
        ("xlcontains", Variant::Integer(0)),
        ("xldoesnotcontain", Variant::Integer(1)),
        ("xlbeginswith", Variant::Integer(2)),
        ("xlendswith", Variant::Integer(3)),
        ("xlduplicate", Variant::Integer(1)),
        ("xlunique", Variant::Integer(2)),
        ("xltop10top", Variant::Integer(1)),
        ("xltop10bottom", Variant::Integer(0)),
        ("xlaboveaverage", Variant::Integer(0)),
        ("xlbelowaverage", Variant::Integer(1)),
        ("xlsrcrange", Variant::Integer(1)),
        ("xlsrcexternal", Variant::Integer(0)),
        ("xlwait", Variant::Integer(2)),
        ("xldefault", Variant::Integer(1)),
        ("xlibeam", Variant::Integer(3)),
        ("xlnorthwestarrow", Variant::Integer(4)),
        ("vbcrlf", Variant::Str("\r\n".into())),
        ("vblf", Variant::Str("\n".into())),
        ("vbcr", Variant::Str("\r".into())),
        ("vbtab", Variant::Str("\t".into())),
        ("vbnullstring", Variant::Str(String::new().into())),
        ("vbnullchar", Variant::Str("\0".into())),
        ("vbbinarycompare", Variant::Integer(0)),
        ("vbtextcompare", Variant::Integer(1)),
        ("vbdatabasecompare", Variant::Integer(2)),
        ("vbuppercase", Variant::Integer(1)),
        ("vblowercase", Variant::Integer(2)),
        ("vbpropercase", Variant::Integer(3)),
        ("vbwide", Variant::Integer(4)),
        ("vbnarrow", Variant::Integer(8)),
        ("vbkatakana", Variant::Integer(16)),
        ("vbhiragana", Variant::Integer(32)),
        ("vbunicode", Variant::Integer(64)),
        ("vbfromunicode", Variant::Integer(128)),
        ("vbusesystemdayofweek", Variant::Integer(0)),
        ("vbsunday", Variant::Integer(1)),
        ("vbmonday", Variant::Integer(2)),
        ("vbtuesday", Variant::Integer(3)),
        ("vbwednesday", Variant::Integer(4)),
        ("vbthursday", Variant::Integer(5)),
        ("vbfriday", Variant::Integer(6)),
        ("vbsaturday", Variant::Integer(7)),
        ("xlerrnull", Variant::Integer(2000)),
        ("xlerrdiv0", Variant::Integer(2007)),
        ("xlerrvalue", Variant::Integer(2015)),
        ("xlerrref", Variant::Integer(2023)),
        ("xlerrname", Variant::Integer(2029)),
        ("xlerrnum", Variant::Integer(2036)),
        ("xlerrna", Variant::Integer(2042)),
        ("vbnormal", Variant::Integer(0)),
        ("vbreadonly", Variant::Integer(1)),
        ("vbhidden", Variant::Integer(2)),
        ("vbsystem", Variant::Integer(4)),
        ("vbvolume", Variant::Integer(8)),
        ("vbdirectory", Variant::Integer(16)),
        ("vbarchive", Variant::Integer(32)),
        ("xlgeneral", Variant::Integer(1)),
        ("xlleft", Variant::Integer(-4131)),
        ("xlcenter", Variant::Integer(-4108)),
        ("xlright", Variant::Integer(-4152)),
        ("xlfill", Variant::Integer(5)),
        ("xljustify", Variant::Integer(-4130)),
        ("xlcenteracrossselection", Variant::Integer(7)),
        ("xldistributed", Variant::Integer(-4117)),
        ("xltop", Variant::Integer(-4160)),
        ("xlbottom", Variant::Integer(-4107)),
        ("xlnone", Variant::Integer(-4142)),
        ("xlautomatic", Variant::Integer(-4105)),
        ("xlunderlinestylesingle", Variant::Integer(2)),
        ("xlunderlinestyledouble", Variant::Integer(-4119)),
        ("xlunderlinestylenone", Variant::Integer(-4142)),
        ("xlascending", Variant::Integer(1)),
        ("xltoptobottom", Variant::Integer(1)),
        ("xlyes", Variant::Integer(1)),
        ("xland", Variant::Integer(1)),
        ("xldescending", Variant::Integer(2)),
        ("xllefttoright", Variant::Integer(2)),
        ("xlno", Variant::Integer(2)),
        ("xlor", Variant::Integer(2)),
        ("xlguess", Variant::Integer(0)),
        ("xlsortonvalues", Variant::Integer(0)),
        ("xltop10items", Variant::Integer(3)),
        ("xlfiltervalues", Variant::Integer(7)),
        ("xlpasteall", Variant::Integer(-4104)),
        ("xlpastevalues", Variant::Integer(-4163)),
        ("xlpasteformulas", Variant::Integer(-4123)),
        ("xlpasteformats", Variant::Integer(-4122)),
        ("xlpastecolumnwidths", Variant::Integer(8)),
        ("xlpastevaluesandnumberformats", Variant::Integer(12)),
        ("xledgeleft", Variant::Integer(7)),
        ("xledgetop", Variant::Integer(8)),
        ("xledgebottom", Variant::Integer(9)),
        ("xledgeright", Variant::Integer(10)),
        ("xlinsidevertical", Variant::Integer(11)),
        ("xlinsidehorizontal", Variant::Integer(12)),
        ("xlhairline", Variant::Integer(1)),
        ("xlthin", Variant::Integer(2)),
        ("xlmedium", Variant::Integer(-4138)),
        ("xlthick", Variant::Integer(4)),
        ("xlcontinuous", Variant::Integer(1)),
        ("xldash", Variant::Integer(-4115)),
        ("xldot", Variant::Integer(-4118)),
        ("xldouble", Variant::Integer(-4119)),
        ("xllinestylenone", Variant::Integer(-4142)),
        ("xla1", Variant::Integer(1)),
        ("xlportrait", Variant::Integer(1)),
        ("xlr1c1", Variant::Integer(-4150)),
        ("xlcsv", Variant::Integer(6)),
        ("xlopenxmlworkbook", Variant::Integer(51)),
        ("xlopenxmlworkbookmacroenabled", Variant::Integer(52)),
        ("xllandscape", Variant::Integer(2)),
        ("vbblack", Variant::Integer(0)),
        ("vbred", Variant::Integer(255)),
        ("vbgreen", Variant::Integer(65280)),
        ("vbyellow", Variant::Integer(65535)),
        ("vbblue", Variant::Integer(16711680)),
        ("vbmagenta", Variant::Integer(16711935)),
        ("vbcyan", Variant::Integer(16776960)),
        ("vbwhite", Variant::Integer(16777215)),
        ("vbtrue", Variant::Boolean(true)),
        ("vbfalse", Variant::Boolean(false)),
        ("vbok", Variant::Integer(1)),
        ("vbcancel", Variant::Integer(2)),
        ("vbyes", Variant::Integer(6)),
        ("vbno", Variant::Integer(7)),
    ];
    let body: String = constants
        .iter()
        .enumerate()
        .map(|(i, (name, _))| format!("Cells({}, 1).Value = {name}\n", i + 1))
        .collect();
    let vm = run(&body, "").unwrap_or_else(|e| panic!("{e}"));
    for (i, (name, expected)) in constants.iter().enumerate() {
        let got = vm.get_cell(i as u32 + 1, 1);
        let got = match (expected, got) {
            (Variant::Str(text), Variant::Empty) if text.is_empty() => {
                Variant::Str(String::new().into())
            }
            (_, got) => got,
        };
        assert_eq!(&got, expected, "{name}");
    }
}

#[track_caller]
fn text_at(vm: &Vm, row: u32, col: u32) -> String {
    vba_to_str(&vm.get_cell(row, col))
}

/// xlwings #2621/#2811: a `Range` object keeps pointing at the same cells
/// when rows or columns are inserted or deleted around it.
#[test]
fn range_variables_follow_row_and_column_edits() {
    let vm = run(
        "Dim r As Range, q As Range, s As Range, w As Range, gone As Range\n\
         Set r = Range(\"B5:C6\")\n\
         Set q = Range(\"B5:C6\")\n\
         Set s = Range(\"D10:E11\")\n\
         Set w = Range(\"A3:A8\")\n\
         Set gone = Range(\"A2\")\n\
         Rows(2).Insert\n\
         Columns(1).Insert\n\
         Range(\"D10\").EntireRow.Insert\n\
         Rows(\"4:5\").Delete\n\
         Cells(1, 26).Value = r.Address & \"|\" & r.Row\n\
         Cells(1, 27).Value = q.Address & \"|\" & q.Rows.Count & \"|\" & q.Columns.Count\n\
         Cells(1, 28).Value = s.Address\n\
         Cells(1, 29).Value = w.Address\n\
         Cells(1, 30).Value = gone.Address\n\
         Rows(3).Delete\n\
         Cells(1, 31).Value = (gone Is Nothing)",
        "",
    )
    .unwrap();
    // B5:C6 -> row insert at 2 -> B6:C7 -> column insert at A -> C6:D7 ->
    // delete rows 4:5 -> C4:D5.
    assert_eq!(text_at(&vm, 1, 26), "$C$4:$D$5|4");
    assert_eq!(text_at(&vm, 1, 27), "$C$4:$D$5|2|2");
    // D10:E11 -> E11:F12 -> row insert at 10 -> E12:F13 -> E10:F11.
    assert_eq!(text_at(&vm, 1, 28), "$E$10:$F$11");
    // A3:A8 -> A4:A9 -> B4:B9 -> (row 10 is below it) -> rows 4:5 go -> B4:B7.
    assert_eq!(text_at(&vm, 1, 29), "$B$4:$B$7");
    assert_eq!(text_at(&vm, 1, 30), "$B$3");
    assert_eq!(text_at(&vm, 1, 31), "True");
}

/// Methods on a `Set` Range variable run like the chained form.
#[test]
fn range_variable_methods_run_like_chained_ranges() {
    let vm = run(
        "Dim s As Range, t As Range\n\
         Range(\"A1\").Value = 1\n\
         Range(\"A2\").Value = 2\n\
         Range(\"A3\").Value = 3\n\
         Set s = Range(\"A2\")\n\
         s.Insert Shift:=xlDown\n\
         Range(\"B1\").Value = s.Address\n\
         Set t = Range(\"A1\")\n\
         t.Copy Range(\"C1\")\n\
         t.Copy Destination:=Cells(2, 3)\n\
         Set t = Range(\"A4\")\n\
         t.Delete Shift:=xlUp\n\
         s.Select",
        "",
    )
    .unwrap();
    assert_eq!(text_at(&vm, 1, 2), "$A$3");
    assert_eq!(text_at(&vm, 2, 1), "");
    assert_eq!(text_at(&vm, 3, 1), "2");
    assert_eq!(text_at(&vm, 4, 1), "");
    assert_eq!(text_at(&vm, 1, 3), "1");
    assert_eq!(text_at(&vm, 2, 3), "1");
}

#[test]
fn business_macro_behaviours_match_excel() {
    let body = "Sub T()
Range(\"A1\").Value = Application.ScreenUpdating
Application.ScreenUpdating = False
Range(\"A2\").Value = Application.ScreenUpdating
Range(\"A3\").Value = vbObjectError
Range(\"A4\").Value = WorksheetFunction.Round(1.005, 2)
Dim a
a = 1
Bump (a)
Range(\"A5\").Value = a
Range(\"B1:B3\").Value = 2
Range(\"C1:C3\").FormulaR1C1 = \"=RC[-1]*10\"
Range(\"D1\").Formula = \"=B1+1\"
Range(\"D1:D3\").FillDown
Range(\"A6\").Value = Range(\"C3\").Formula & \" \" & Range(\"D3\").Formula
With Range(\"E1\")
.Value = 4
.Offset(1, 0).Value = .Value * 2
End With
End Sub
Sub Bump(x)
x = x + 1
End Sub";
    let vm = run(body, "").unwrap_or_else(|e| panic!("{e}"));
    let value = |row, col| vm.cells().get(&(row, col)).map(|cell| cell.value.clone());
    assert_eq!(value(1, 1), Some(Variant::Boolean(true)));
    assert_eq!(value(2, 1), Some(Variant::Boolean(false)));
    assert_eq!(value(3, 1), Some(Variant::Integer(-2_147_221_504)));
    assert_eq!(value(4, 1), Some(Variant::Float(1.01)));
    assert_eq!(value(5, 1), Some(Variant::Integer(1)));
    assert_eq!(value(6, 1), Some(Variant::Str("=B3*10 =B3+1".into())));
    assert_eq!(value(2, 5), Some(Variant::Integer(8)));
}
