//! Small VBA programs that reach the rarer statement and expression paths:
//! each one's messages or error are pinned in `stmt_sweep_expected.txt`.

use super::*;
use crate::parser;

const CLASS: &str = "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = \"Thing\"\n\
Public V As Long\nPublic Child As Range\n\
Public Function Twice(n) As Long\n    Twice = n * 2\nEnd Function\n\
Public Function Self() As Thing\n    Set Self = Me\nEnd Function\n\
Public Sub Bump(Optional by As Long = 1)\n    V = V + by\nEnd Sub\n\
Public Property Get Doubled() As Long\n    Doubled = V * 2\nEnd Property\n\
Public Property Let Doubled(x As Long)\n    V = x / 2\nEnd Property\n\
Public Property Get Holder() As Range\n    Set Holder = Child\nEnd Property\n\
Public Property Set Holder(r As Range)\n    Set Child = r\nEnd Property\n";

const SNIPPETS: &[&str] = &[
    // For Each over ranges, collections and dictionaries
    "For Each c In Range(\"A1:A5\")\nc.Value = c.Row\nIf c.Row = 3 Then Exit For\nNext\nMsgBox Range(\"A3\").Value & Range(\"A4\").Value",
    "Dim r As Range\nSet r = Range(\"B1:B3\")\nFor Each c In r\nc.Value = 1\nNext\nMsgBox Application.Sum(r)",
    "Dim r As Range\nFor Each c In r\nNext",
    "Dim d As New Scripting.Dictionary\nd.Add \"a\", 1\nd.Add \"b\", 2\nFor Each k In d\nMsgBox k & d(k)\nNext",
    "Dim c As New Collection\nc.Add 5\nc.Add 6\nFor Each v In c\nMsgBox v\nIf v = 5 Then Exit For\nNext",
    "For Each ws In Worksheets\nMsgBox ws.Name\nNext",
    "For Each x In Array(1, 2, 3)\nIf x = 2 Then Exit For\nMsgBox x\nNext",
    "For Each c In Range(\"A1:B2\").Rows\nMsgBox c.Address\nNext",
    "For Each c In Range(\"A1:B2\").Columns\nMsgBox c.Address\nNext",
    "For Each a In Union(Range(\"A1\"), Range(\"C3\")).Areas\nMsgBox a.Address\nNext",
    // Select Case forms
    "For Each x In Array(1, 5, 9, \"b\")\nSelect Case x\nCase Is < 2: MsgBox \"lt\"\nCase Is <= 5: MsgBox \"le\"\nCase Is >= 9: MsgBox \"ge\"\nCase Else: MsgBox \"else\"\nEnd Select\nNext",
    "x = 4\nSelect Case x\nCase Is <> 4: MsgBox \"ne\"\nCase Is = 4: MsgBox \"eq\"\nEnd Select\nSelect Case x\nCase Is > 9: MsgBox \"gt\"\nCase 1 To 3, 4: MsgBox \"list\"\nEnd Select",
    "x = \"B\"\nSelect Case x\nCase \"a\" To \"c\": MsgBox \"in\"\nCase Else: MsgBox \"out\"\nEnd Select",
    // class calls as statements
    "Dim t As New Thing\nt.Bump\nt.Bump 3\nt.Twice 4\nt.Self\nMsgBox t.V & \" \" & t.Doubled\nt.Doubled = 10\nMsgBox t.V",
    "Dim t As New Thing\nSet t.Holder = Range(\"C2\")\nMsgBox t.Holder.Address & \" \" & t.Child.Row",
    "Dim t As New Thing\nt.Nope 1",
    "Dim t As Thing\nt.Bump",
    "Dim t As New Thing\nx = t.Nope",
    // range and worksheet methods
    "Range(\"A1\").Value = 1\nRange(\"A1\").ClearContents\nMsgBox IsEmpty(Range(\"A1\").Value)",
    "Range(\"A1:B2,C3\").ClearContents",
    "Range(\"A1\").ClearContents 1",
    "Range(\"A1\").Frobnicate",
    "Range(\"A1\").Frobnicate 1, 2",
    "ActiveSheet.Calculate 1",
    "ActiveSheet.Frob",
    "Dim d As New Scripting.Dictionary\nd.Frob",
    "Dim d As Scripting.Dictionary\nd.RemoveAll",
    "With Range(\"A1\")\n.Frob\nEnd With",
    "Range(\"A1:A3\").Value = 7\nRange(\"A1:A3\").Clear\nMsgBox Range(\"A2\").Value = \"\"",
    "Range(\"A1:B2\").Value = 5\nMsgBox Range(\"B2\").Value",
    "Cells(2, 2).Value = 3\nCells(2, 2).ClearContents\nMsgBox Cells(2, 2).Value = \"\"",
    "NoSuchSub 1, 2",
    "Call NoSuchSub",
    // errors and odd expressions
    "x = 1 / 0",
    "x = 5 Mod 0",
    "x = 5 \\ 0",
    "x = \"a\" * 2",
    "x = -\"a\"",
    "x = Not \"a\"",
    "x = 2 ^ 1024",
    "x = CLng(3000000000#)",
    "x = CInt(40000)",
    "x = CByte(300)",
    "Dim a(2)\nx = a(5)",
    "Dim a()\nx = UBound(a)",
    "Dim a(1 To 2, 1 To 3)\nMsgBox UBound(a, 2) & LBound(a, 2) & UBound(a)\nx = UBound(a, 3)",
    "ReDim a(2)\na(1) = 5\nReDim Preserve a(4)\nMsgBox a(1) & UBound(a)",
    "Dim a(1 To 3) As Long\nErase a\nMsgBox a(2)",
    "x = Array(1, 2)(1)\nMsgBox x",
    "MsgBox TypeName(Nothing) & TypeName(Empty) & TypeName(Null) & TypeName(1@) & TypeName(#1/2/2020#)",
    "MsgBox VarType(1) & VarType(1.5) & VarType(\"a\") & VarType(True) & VarType(Empty) & VarType(Null) & VarType(Array())",
    "MsgBox IsNull(Null) & IsNumeric(\"1e3\") & IsDate(\"2020-01-02\") & IsArray(Array()) & IsObject(Range(\"A1\"))",
    "MsgBox 1 = 1.0 & \"a\" < \"b\" & (Null = 1) & (Empty = 0)",
    "MsgBox \"abc\" Like \"a*\" & (\"abc\" Like \"?b?\") & (\"a1\" Like \"a#\") & (\"b\" Like \"[a-c]\") & (\"d\" Like \"[!a-c]\")",
    "MsgBox 7 And 3 & \" \" & (7 Or 8) & \" \" & (7 Xor 2) & \" \" & (True Eqv False) & \" \" & (False Imp True)",
    "Option Compare Text\nMsgBox \"A\" = \"a\"",
    "MsgBox &H10 + &O10 + 1.5E1",
    "MsgBox Format(1234.5, \"#,##0.00\") & \" \" & Format(0.25, \"0%\") & \" \" & Format(#1/2/2020#, \"yyyy-mm-dd\")",
    "MsgBox Format(\"x\", \"@@@\") & Format(5, \"000\") & Format(-5, \"0;(0)\") & Format(0, \"0;-0;zero\")",
    "MsgBox Format(1, \"General Number\") & \"|\" & Format(1, \"Currency\") & \"|\" & Format(1, \"Fixed\") & \"|\" & Format(1, \"Standard\") & \"|\" & Format(0.5, \"Percent\") & \"|\" & Format(1, \"Yes/No\") & \"|\" & Format(0, \"True/False\") & \"|\" & Format(1, \"On/Off\")",
    "MsgBox Format(#1/2/2020 3:04:05 PM#, \"Long Date\") & \"|\" & Format(#1/2/2020#, \"Short Date\") & \"|\" & Format(#3:04:05 PM#, \"Long Time\") & \"|\" & Format(#3:04:05 PM#, \"Short Time\") & \"|\" & Format(#3:04:05 PM#, \"Medium Time\")",
    "MsgBox StrComp(\"a\", \"B\") & StrComp(\"a\", \"B\", 1) & StrComp(\"b\", \"b\") & InStrRev(\"abcabc\", \"b\") & InStr(2, \"abcabc\", \"b\")",
    "MsgBox Replace(\"aaa\", \"a\", \"b\", 2, 1) & Mid(\"hello\", 2) & Left(\"hi\", 5) & Right(\"hi\", 1) & Trim(\"  x \") & LTrim(\" y\") & RTrim(\"z \")",
    "MsgBox Join(Split(\"a,b,,c\", \",\"), \"-\") & UBound(Split(\"\")) & UBound(Split(\"a b c\", \" \", 2))",
    "MsgBox Val(\"12abc\") & Val(\"&H1F\") & Val(\" 1 2 \") & Val(\"1e2\")",
    "MsgBox Hex(255) & Oct(8) & Chr(65) & Asc(\"a\") & ChrW(9731) & AscW(\"b\")",
    "MsgBox Round(2.5) & Round(3.5) & Round(2.567, 2) & Fix(-2.5) & Int(-2.5) & Sgn(-3) & Abs(-2)",
    "MsgBox DateSerial(2020, 13, 1) & \"|\" & TimeSerial(25, 0, 0) & \"|\" & Weekday(#1/5/2020#) & \"|\" & WeekdayName(1) & \"|\" & MonthName(2, True)",
    "MsgBox DatePart(\"q\", #5/1/2020#) & DatePart(\"y\", #2/1/2020#) & DatePart(\"ww\", #1/8/2020#) & DateAdd(\"m\", 1, #1/31/2020#) & DateDiff(\"d\", #1/1/2020#, #3/1/2020#)",
    "MsgBox IIf(1 > 2, \"a\", \"b\") & Choose(2, \"x\", \"y\") & Switch(False, 1, True, 2)",
    "MsgBox Space(2) & \"|\" & String(3, \"ab\") & \"|\" & StrConv(\"ab cd\", 3) & \"|\" & LCase(\"AB\") & UCase(\"cd\")",
    "Dim x As Variant\nx = Empty\nMsgBox IsEmpty(x) & IsMissing(x)",
    "On Error GoTo h\nx = 1 / 0\nExit Sub\nh:\nMsgBox Err.Number & Err.Description\nResume Next",
    "On Error Resume Next\nErr.Raise 513, \"src\", \"custom\"\nMsgBox Err.Number & Err.Source & Err.Description\nErr.Clear\nMsgBox Err.Number",
    "Err.Raise 9",
    "Err.Raise 1004, , \"boom\"",
    "Dim i As Integer\ni = 32767\ni = i + 1",
    "Dim s As String * 3\ns = \"abcdef\"\nMsgBox s",
    "Const K = 3\nMsgBox K * 2",
    "Static n\nn = n + 1\nMsgBox n",
    "GoSub x\nMsgBox \"back\"\nExit Sub\nx:\nMsgBox \"in\"\nReturn",
    "i = 0\nDo\ni = i + 1\nLoop Until i >= 3\nDo While i > 0\ni = i - 1\nLoop\nWhile i < 2\ni = i + 1\nWend\nMsgBox i",
    "For i = 10 To 1 Step -3\nMsgBox i\nNext",
    "For i = 1 To 3\nIf i = 2 Then GoTo skip\nMsgBox i\nskip:\nNext",
    "Debug.Print 1; 2, \"x\"\nDebug.Assert True",
    "Application.ScreenUpdating = False\nApplication.DisplayAlerts = False\nApplication.EnableEvents = True\nMsgBox Application.ScreenUpdating",
    "MsgBox Application.Version & \" \" & Application.Name",
    "Beep\nDoEvents\nMsgBox \"ok\"",
    "Randomize 1\nx = Rnd\nMsgBox x >= 0 And x < 1",
    "Dim o As Object\nSet o = Nothing\nMsgBox o Is Nothing",
    "Set x = New Collection\nx.Add 1, \"k\"\nx.Remove \"k\"\nMsgBox x.Count",
    "Dim c As New Collection\nc.Add 1, Before:=1",
    "Dim c As New Collection\nc.Add \"a\"\nc.Add \"b\", , 1\nMsgBox c(1)\nc.Add \"z\", After:=2\nMsgBox c(3)",
];

fn run_one(body: &str) -> String {
    let main_src = format!("Attribute VB_Name = \"Main\"\nSub T()\n{body}\nEnd Sub\n");
    let main = match parser::parse(&main_src) {
        Ok(program) => program,
        Err(e) => return format!("PARSE {e}"),
    };
    let class = parser::parse(CLASS).expect("class parses");
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    let result = vm.run_sub_multi(
        &[("main".to_string(), main), ("thing".to_string(), class)],
        "T",
    );
    let messages = vm.take_messages().join(" | ");
    match result {
        Ok(()) => format!("OK {messages}"),
        Err(e) => format!("ERR {e} [{messages}]"),
    }
}

#[test]
fn statement_and_expression_sweep() {
    let lines: Vec<String> = SNIPPETS
        .iter()
        .enumerate()
        .map(|(i, body)| format!("{i}: {}", run_one(body)))
        .collect();
    let got = lines.join("\n") + "\n";
    if std::env::var_os("UPDATE_EXPECT").is_some() {
        std::fs::write("src/vm/stmt_sweep_expected.txt", &got).unwrap();
        return;
    }
    assert_eq!(got, include_str!("stmt_sweep_expected.txt"));
}
