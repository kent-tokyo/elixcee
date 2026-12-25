Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A1:C7").Sort Key1:=Range("B1"), Order1:=2, Header:=1
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A1:C7").Sort Range("A1"), 1, Header:=0, MatchCase:=True
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort "C2", DataOption1:=1
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Range("A2"), 1, Range("B2"), , 2, Range("C2"), 1, 2
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A1:C7").Sort Key1:=Range("A1"), Orientation:=2
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Key1:=Range("A2"), SortMethod:=2, OrderCustom:=1
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Key1:=Range("A2"), OrderCustom:=3
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Header:=2
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Key1:=5
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Key1:="nope!!"
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Key1:=Range("Z1")
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Bogus:=1
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C3,A5:C6").Sort Key1:=Range("A2")
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Dim k As Range
Range("A2:C7").Sort Key1:=k
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Dim c As New Collection
Range("A2:C7").Sort Key1:=c
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Range("A2"),1,Range("B2"),,1,Range("C2"),1,2,1,False,1,1,0,0,0,9
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A2:C7").Sort Key1:=Range("A2"), Header:="x"
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
With ws.Sort
.SortFields.Clear
.SortFields.Add Key:=Range("B1"), SortOn:=0, Order:=2, DataOption:=0
.SetRange Range("A1:C7")
.Header = 1
.MatchCase = False
.Orientation = 1
.SortMethod = 1
.Apply
End With
MsgBox ws.Sort.SortFields.Count & " " & ws.Sort.Header & ws.Sort.MatchCase & ws.Sort.Orientation & ws.Sort.SortMethod
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Set ss = ws.Sort
ss.SortFields.Add2 Range("A1"), CustomOrder:="c, b, A"
ss.SortFields.Add Range("B1"), CustomOrder:=""
Set f = ss.SortFields.Item(1)
f.Order = 2
f.DataOption = 1
MsgBox f.Order & f.DataOption & TypeName(f)
f.Order = 1
ss.SortFields.Item(2).Delete
MsgBox ss.SortFields.Count
ss.SetRange Range("A1:C7")
ss.Header = 0
ss.Apply
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Item 1, 2
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
x = ws.Sort.SortFields.Item(1).Order
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Set f = ws.Sort.SortFields.Add(Range("A1"))
f.Delete
f.Delete
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.Apply
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SetRange Range("A1:C7")
ws.Sort.Apply
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Add Range("A1")
ws.Sort.SetRange Range("A1:A2,C3")
ws.Sort.Apply
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Add
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Add Range("A1"), 1
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Add Range("A1"), CustomOrder:=5
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Add Range("A1"), SubField:="x"
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SortFields.Add Range("A1"), Order:="x"
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.SetRange 1, 2
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Dim r As Range
ws.Sort.SetRange r
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Set c = New Collection
ws.Sort.SetRange c
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Sheets.Add
Sheets("sheet1").Sort.SetRange Range("A1")
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.Frob
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
ws.Sort.Frob = 1
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
x = ws.Sort.Frob
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Set x = ws.Sort.Frob
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
x = ws.Sort.Rng Is Nothing
MsgBox ws.Sort.Rng Is Nothing
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Code")
Range("A2:C2").Value = Array("b", 2, "10")
Range("A3:C3").Value = Array("A", 1, "9")
Range("A4:C4").Value = Array("a", True, "x")
Range("A5:C5").Value = Array("c", 3.5, "")
Range("B6").Value = CVErr(2007)
Range("A6").Value = "d"
Range("A1:C7").Sort Range("A1"), Header:=0
Range("A2:C7").Sort Range("B2"), Header:=2
Range("A1:C7").Sort Range("C1"), Header:=0
s = ""
For r = 1 To 7
s = s & Cells(r, 1).Text & ":" & Cells(r, 2).Text & ":" & Cells(r, 3).Text & " "
Next
MsgBox s
