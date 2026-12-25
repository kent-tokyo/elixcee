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
    // module-level state, records and arrays
    "Dim m(1 To 3) As Long\nPrivate Type P\nX As Long\nY As String\nEnd Type\nDim pt As P||m(2) = 5\nErase m\nMsgBox m(2)\npt.X = 3\npt.Y = \"q\"\nMsgBox pt.X & pt.Y",
    "Type Q\nA As Long\nEnd Type||Dim qs(1 To 2) As Q\nqs(1).A = 4\nMsgBox qs(1).A + qs(2).A\nqs(3).A = 1",
    "Dim d As Object||Set d = CreateObject(\"Scripting.Dictionary\")\nd(\"a\") = 1\nd(\"a\") = d(\"a\") + 1\nd.Item(\"b\") = 7\nMsgBox d(\"a\") & d.Item(\"b\") & d.Count\nd.Remove \"a\"\nMsgBox d.Exists(\"a\")\nd.RemoveAll\nMsgBox d.Count",
    "Dim d As New Scripting.Dictionary\nd.CompareMode = 1\nd.Add \"A\", 1\nMsgBox d.Exists(\"a\")\nd.CompareMode = 0",
    "Dim d As New Scripting.Dictionary\nd.CompareMode = 7",
    "Dim d As New Scripting.Dictionary\nd.Add \"k\", 1\nd.Add \"k\", 2",
    "Dim d As New Scripting.Dictionary\nd.Item(\"a\", \"b\") = 1",
    "Dim d As Scripting.Dictionary\nd.Add \"k\", 1",
    "Dim c As Collection\nc.Add 1",
    "Dim c As New Collection\nc.Remove 3",
    "Dim c As New Collection\nc.Add 1\nc.Remove 1\nMsgBox c.Count",
    "Dim a() As Long\nReDim a(1 To 2)\na(2) = 9\nReDim Preserve a(1 To 4)\nMsgBox a(2) & UBound(a)\nReDim a(0)\nMsgBox a(0)",
    "Dim a() As String\nReDim a(2, 3)\nMsgBox UBound(a, 1) & UBound(a, 2) & \"[\" & a(1, 1) & \"]\"",
    "Dim a(2) As Variant\na(5) = 1",
    "Dim x As Long\nx(1) = 2",
    "Dim a As Variant\na = Array(1, 2, 3)\na(1) = 9\nMsgBox Join(a, \",\")",
    // worksheets and ranges
    "Worksheets.Add\nMsgBox ActiveSheet.Name & Worksheets.Count\nSheets.Add\nMsgBox Worksheets.Count",
    "Set ws = ActiveWorkbook.Worksheets(1)\nMsgBox ws.Name\nSet wb = ActiveWorkbook\nMsgBox wb.Worksheets.Count",
    "Range(\"A1:A3\").Value = 1\nRange(\"A2\").EntireRow.Delete\nMsgBox Range(\"A3\").Value & \"|\" & Range(\"A2\").Value\nRange(\"A1\").EntireRow.Insert\nMsgBox Range(\"A2\").Value",
    "Range(\"A1\").Value = 1\nColumns(\"A\").Insert\nMsgBox Range(\"B1\").Value\nColumns(\"A\").Delete\nMsgBox Range(\"A1\").Value",
    "Range(\"A1\").Value = 3\nRange(\"A2\").Value = 1\nRange(\"A3\").Value = 2\nRange(\"A1:A3\").Sort Key1:=Range(\"A1\"), Order1:=xlAscending\nMsgBox Range(\"A1\").Value & Range(\"A2\").Value & Range(\"A3\").Value",
    "Range(\"A1\").Value = \"h\"\nRange(\"A2\").Value = 1\nRange(\"A1:A2\").AutoFilter Field:=1, Criteria1:=\"1\"\nMsgBox \"f\"",
    "Range(\"A1\").Value = 5\nRange(\"A1\").Copy Range(\"C1\")\nRange(\"A1\").Copy Destination:=Range(\"D1\")\nMsgBox Range(\"C1\").Value & Range(\"D1\").Value",
    "Range(\"A1\").Value = 5\nRange(\"A1\").Offset(1, 1).Value = 6\nMsgBox Range(\"B2\").Value\nRange(\"A1\").Resize(2, 2).Value = 7\nMsgBox Range(\"B2\").Value",
    "Worksheets(1).Range(\"B2\").Value = 4\nSheets(1).Cells(2, 2).Value = Sheets(1).Cells(2, 2).Value + 1\nMsgBox Range(\"B2\").Value",
    "Range(\"A1\").Clear\nRange(\"A1\").Delete\nRange(\"A1\").Select\nRange(\"A1\").Activate\nMsgBox ActiveCell.Address",
    "Range(\"A1\").Frob",
    "ActiveSheet.Frob",
    "ActiveSheet.Calculate\nActiveSheet.Activate\nMsgBox \"a\"",
    "Range(\"A1\").Value = 2\nWith Range(\"A1\")\n.Value = .Value * 3\n.Font.Bold = True\n.Interior.Color = RGB(255, 0, 0)\nEnd With\nMsgBox Range(\"A1\").Value & Range(\"A1\").Font.Bold",
    "With Range(\"A1\")\n.ClearContents\n.Frob\nEnd With",
    "Dim r As Range\nSet r = Range(\"A1\")\nr.NumberFormat = \"0.00\"\nr.Frob = 1\nMsgBox r.NumberFormat",
    "Dim r As Range\nr.Value = 1",
    "Dim r As Range\nSet r = Range(\"A1:B2\")\nMsgBox r.Rows.Count & r.Columns.Count & r.Count & r.Cells(2, 2).Address",
    "Dim ws As Worksheet\nSet ws = ActiveSheet\nws.Range(\"A1\").Value = 8\nws.Cells(1, 2).Value = ws.Range(\"A1\").Value\nMsgBox ws.Range(\"B1\").Value & ws.UsedRange.Address",
    "Dim ws As Worksheet\nSet ws = ActiveSheet\nws.Name = \"Data\"\nMsgBox ActiveSheet.Name\nSet ws = Nothing\nMsgBox ws Is Nothing",
    // class instances: properties, object arrays, errors
    "Dim ts(1 To 2) As Thing\nSet ts(1) = New Thing\nts(1).V = 3\nMsgBox ts(1).V\nSet ts(2) = Range(\"A1\")",
    "Dim t As New Thing\nt.V = 4\nt.Doubled = t.Doubled + 2\nMsgBox t.V\nSet t.Nope = Range(\"A1\")",
    "Dim t As Thing\nt.V = 1",
    "Dim t As Thing\nSet t.Holder = Range(\"A1\")",
    "Dim t As New Thing\nDim u As Thing\nSet u = t\nu.V = 9\nMsgBox t.V & (u Is t) & TypeName(u)",
    "Dim t As New Thing\nMsgBox t.Twice(t.Twice(2)) & t.Self.Twice(1)",
    "Dim t As New Thing\nSet t.Child = Range(\"B5\")\nMsgBox t.Child.Row & t.Holder.Column",
    "Dim t As New Thing\nCall t.Bump(2)\nCall t.Bump\nMsgBox t.V",
    // errors and handlers
    "On Error Resume Next\nx = 1 / 0\nMsgBox Err.Number & Err.Description\nErr.Clear\nMsgBox Err.Number\nOn Error GoTo 0\nMsgBox \"z\"",
    "On Error GoTo h\nErr.Raise 1000, \"me\", \"custom\"\nExit Sub\nh:\nMsgBox Err.Number & Err.Source & Err.Description\nResume Next",
    "On Error GoTo h\nx = 1 / 0\nMsgBox \"after\"\nExit Sub\nh:\nMsgBox \"h\"\nResume Next",
    "Err.Raise 5",
    "Error 11",
    "Sub Inner()\nErr.Raise 7, , \"deep\"\nEnd Sub||On Error Resume Next\nInner\nMsgBox Err.Number & Err.Description",
    "Function F(ByRef a)\na = a + 1\nF = a\nEnd Function||x = 1\ny = F(x)\nMsgBox x & y\nCall F(x)\nMsgBox x",
    "Sub S(ByVal a, Optional b = 2, Optional c)\nMsgBox a & b & IsMissing(c)\nEnd Sub||S 1\nS 1, 3, 4\nS a:=1, c:=5\nCall S(7)",
    "Function G(ParamArray xs())\nG = UBound(xs) + 1\nEnd Function||MsgBox G() & G(1, 2, 3)",
    "Sub R(arr() As Long)\narr(1) = 5\nEnd Sub||Dim a(1 To 2) As Long\nR a\nMsgBox a(1)",
    "Function H() As Range\nSet H = Range(\"D4\")\nEnd Function||x = 1\nH().Value = 2",
    "Function H() As Range\nSet H = Range(\"D4\")\nEnd Function||MsgBox H().Address & H.Row\nSet z = H()\nMsgBox z.Column",
    "Function Obj() As Object\nSet Obj = New Collection\nEnd Function||Set c = Obj()\nc.Add 1\nMsgBox c.Count",
    "Private Sub P(r As Range)\nr.Value = 11\nEnd Sub||P Range(\"E1\")\nP Cells(2, 5)\nMsgBox Range(\"E1\").Value + Range(\"E2\").Value",
    // operators and conversions
    "MsgBox 7 \\ 2 & \" \" & 7 Mod 3 & \" \" & -7 Mod 3 & \" \" & 2 ^ 10 & \" \" & (5 Xor 3) & \" \" & (Not 0)",
    "MsgBox \"abc\" Like \"a*\" & \"x1\" Like \"x#\" & \"b\" Like \"[a-c]\" & \"d\" Like \"[!a-c]\"",
    "MsgBox CStr(1.5) & CInt(2.5) & CInt(3.5) & CLng(-1.5) & CDbl(\"2.25\") & CBool(\"True\") & CByte(7) & CSng(0.5) & CCur(1.23456)",
    "MsgBox CDate(\"2020-03-04\") & \"|\" & CVar(3) & \"|\" & CLngLng(5) & \"|\" & Fix(-2.7) & Int(-2.7) & Sgn(-3) & Abs(-4)",
    "MsgBox IsNumeric(\"1e3\") & IsNumeric(\"x\") & IsDate(\"2020-01-01\") & IsArray(Array()) & IsNull(Null) & VarType(1.5) & VarType(\"s\")",
    "MsgBox Hex(255) & Oct(8) & Asc(\"A\") & Chr(66) & ChrW(67) & AscW(\"D\") & Space(2) & String(3, \"z\")",
    "MsgBox InStrRev(\"abcabc\", \"b\") & InStr(3, \"abcabc\", \"b\") & Replace(\"aaa\", \"a\", \"b\", 2, 1) & StrConv(\"ab\", vbUpperCase) & LCase(\"Q\")",
    "MsgBox DateAdd(\"m\", 1, #1/31/2020#) & \"|\" & DateDiff(\"d\", #1/1/2020#, #3/1/2020#) & \"|\" & DateSerial(2020, 14, 1) & \"|\" & TimeSerial(25, 0, 0)",
    "MsgBox Year(#2/3/2021#) & Month(#2/3/2021#) & Day(#2/3/2021#) & Hour(#1:02:03 PM#) & Minute(#1:02:03 PM#) & Second(#1:02:03 PM#) & Weekday(#2/3/2021#, vbMonday)",
    "MsgBox Format(0.5, \"0%\") & Format(1234567, \"#,##0\") & Format(\"x\", \">\") & Format(3, \"000\") & Format(-1, \"0;(0)\")",
    "MsgBox Round(2.5) & Round(3.5) & Round(1.2345, 2) & Sqr(16) & Exp(0) & Log(1) & Atn(0) & Sin(0) & Cos(0) & Tan(0)",
    "MsgBox LBound(Array(1)) & UBound(Split(\"a,b\", \",\")) & Filter(Array(\"ab\", \"cd\"), \"a\")(0) & Join(Filter(Array(\"ab\", \"cd\"), \"a\", False))",
    "x = Empty\ny = Null\nMsgBox IsEmpty(x) & IsNull(y) & (y & \"s\") & Len(x)",
    "MsgBox Trim(\"  a  \") & \"|\" & LTrim(\" b\") & RTrim(\"c \") & \"|\" & Left(\"hello\", 2) & Right(\"hello\", 2) & Mid(\"hello\", 2, 3) & Mid(\"hello\", 4)",
    "s = \"hello\"\nMid(s, 2, 2) = \"EY\"\nMsgBox s",
    "MsgBox Evaluate(\"1+2\") & Application.Evaluate(\"SUM(1,2)\") & [3*3]",
    "MsgBox WorksheetFunction.Max(1, 5, 3) & Application.WorksheetFunction.Min(4, 2) & WorksheetFunction.VLookup(2, Array(1, 2), 1, False)",
    "Range(\"A1:A3\").Value = 1\nRange(\"A1:C1\").Value = 2\nMsgBox Cells(1, 1).End(xlDown).Row & Cells(1, 1).End(xlToRight).Column & Cells(9, 1).End(xlUp).Row & Cells(1, 9).End(xlToLeft).Column\nMsgBox Cells(5, 5).End(xlDown).Row & Cells(5, 5).End(xlToRight).Column & Cells(2, 2).End(xlUp).Column & Cells(2, 2).End(xlToLeft).Row",
    "WorksheetFunction.Sum(1, 2)\nApplication.WorksheetFunction.Max(1)\nMsgBox \"w\"",
    "Range(\"A1:B3\").Value = 1\nSet lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:B3\"), , xlYes)\nWith lo\n.Name = \"Tb\"\n.ShowTotals = True\n.Name = Array(1)\nEnd With",
    "Range(\"A1:B3\").Value = 1\nSet lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:B3\"), , xlYes)\nWith lo\n.Name = \"Tb\"\n.ShowAutoFilter = False\nEnd With\nMsgBox lo.Name & lo.ShowAutoFilter",
    // object-variable chains (object_chain.rs)
    "Dim r As Range\nSet r = Range(\"A1:B2\")\nr.Value = 1\nMsgBox r.End(xlDown).Address & r.End(xlToRight).Address & r.Cells(3).Address & r.Item(2, 1).Address & r.Rows(2).Address & r.Columns(1).Address\nMsgBox r.End",
    "Dim r As Range\nSet r = Range(\"A1:B2\")\nMsgBox r.Rows().Count",
    "Dim ws As Worksheet\nSet ws = ActiveSheet\nMsgBox ws.Range(\"A:A\").Address & ws.Range(\"2:3\").Address & ws.Rows(2).Address & ws.Columns(\"B\").Address & ws.Columns(3).Address & ws.Cells(2).Address & ws.Rows.Count & ws.Columns.Count\nMsgBox ws.Columns(\"zz9\").Address",
    "Dim ws As Worksheet\nSet ws = ActiveSheet\nMsgBox ws.Range(\"nope!!\").Address",
    "Dim ws As Worksheet\nSet ws = ActiveSheet\nMsgBox ws.Rows().Address",
    "Dim r As Range\nSet r = Cells(1048576, 1)\nMsgBox r.End(xlDown).Row\nSet r = Cells(1, 1)\nMsgBox r.End(xlUp).Row & r.End(xlToLeft).Column\nSet r = Cells(1, 16384)\nMsgBox r.End(xlToRight).Column\nMsgBox r.End(7).Row",
    "Range(\"A1:B2\").Value = 1\nRange(\"D4\").Value = 2\nDim r As Range\nSet r = Range(\"A1\").CurrentRegion\nMsgBox r.Address & Range(\"F9\").CurrentRegion.Address & Range(\"C3\").CurrentRegion.Address & Cells(1, 16384).CurrentRegion.Address",
    "Dim r As Range\nSet r = Intersect(Range(\"A1:C3\"), Range(\"B2:D4\"), Range(\"B1:B9\"))\nMsgBox r.Address\nSet r = Intersect(Range(\"A1\"), 5)",
    "Set r = Intersect(Range(\"A1\"))",
    "Set r = Intersect(Range(\"A1\"), Range(\"C3\"))\nMsgBox r Is Nothing",
    "Dim ws As Worksheet\nSet ws = Worksheets.Add(After:=Worksheets(1))\nMsgBox ws.Name & Worksheets.Count\nSet ws = Worksheets.Add(Before:=Worksheets(1), Count:=1, Type:=-4167)\nMsgBox Worksheets(1).Name\nWorksheets.Add , Worksheets(2)\nMsgBox Worksheets.Count",
    "Worksheets.Add After:=\"x\"",
    "Worksheets.Add 1, 2, 3, 4, 5",
    "Worksheets.Add Frob:=1",
    "Dim r As Range\nSet r = Union(Range(\"A1\"), Range(\"C3:D4\"))\nMsgBox r.Areas.Count & r.Count & r.Rows.Count & r.Columns.Count",
    "Dim ws As Worksheet\nSet ws = ActiveSheet\nws.Range(\"A1\").Value = 4\nMsgBox ws.Cells(1, 1) & ws.Range(\"A1\") & ws.UsedRange.Rows.Count\nMsgBox ws.Frob",
    "Range(\"A1\").Validation.Add Type:=1, Operator:=1, Formula1:=\"1\", Formula2:=\"5\"\nDim v As Object\nSet v = Range(\"A1\").Validation\nMsgBox v.Formula1\nMsgBox v",
    "Range(\"A1:B3\").Value = 1\nSet lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:B3\"), , xlYes)\nMsgBox lo.Range.Address & lo.Range.Rows.Count & lo.HeaderRowRange.Address\nMsgBox lo",
    "Dim d As Object\nSet d = New Scripting.Dictionary\nd.Add \"a\", 1\nMsgBox d.Count & d.CompareMode & Join(d.Items, \",\") & Join(d.Keys, \",\")\nd.Add \"r\", Range(\"A1\")\nMsgBox d.Items(0)",
    "Dim d As Object\nSet d = New Scripting.Dictionary\nMsgBox d.Frob",
    "Range(\"A1\").Formula = \"=1+1\"\nRange(\"A2\").Value = 3\nDim r As Range\nSet r = Range(\"A1:A2\")\nMsgBox r.HasFormula & \"|\" & Range(\"A2\").HasFormula & \"|\" & Range(\"A1\").HasFormula & \"|\" & Range(\"A1\").Formula & Range(\"A2\").Formula\nMsgBox r.Offset(1, 0).Address & r.Resize(1).Address\nMsgBox r.Name",
    "Dim r As Range\nSet r = Range(\"A1:A2\")\nr.Name = \"Pair\"\nMsgBox Range(\"Pair\").Address\nr.Frob = 1",
    "Dim r As Range\nSet r = Union(Range(\"A1\"), Range(\"C3\"))\nr.Name = \"Two\"",
    "Dim r As Range\nr.Value = 1",
    "Dim r As Range\nr.Clear",
    "Worksheets.Add\nDim ws As Worksheet\nSet ws = ActiveSheet\nws.Delete\nMsgBox Worksheets.Count\nSet ws = Worksheets(1)\nws.Frob",
    "Dim ws As Worksheet\nSet ws = Worksheets(1)\nws.Activate\nws.Select\nws.Calculate\nMsgBox ws.Index & ws.Visible & ws.CodeName",
];

pub(super) fn run_one(body: &str) -> String {
    // Text before "||" goes at module level (declarations, helper procedures).
    let (module, body) = body.split_once("||").unwrap_or(("", body));
    let main_src = format!("Attribute VB_Name = \"Main\"\n{module}\nSub T()\n{body}\nEnd Sub\n");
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

#[test]
fn parser_never_panics_on_truncated_programs() {
    let mut refused = 0usize;
    for body in SNIPPETS.iter().chain([&CLASS]) {
        let (module, body) = body.split_once("||").unwrap_or(("", body));
        let source = format!("{module}\nSub T()\n{body}\nEnd Sub\n");
        for (cut, _) in source.char_indices().skip(1) {
            if parser::parse(&source[..cut]).is_err() {
                refused += 1;
            }
        }
    }
    assert!(refused > 1000, "refused {refused}");
}
