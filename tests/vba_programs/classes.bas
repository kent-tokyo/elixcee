Dim t As thing
Set t = New thing
t.Name = "root"
Set t.Partner = New thing
t.Child.Name = "leaf"
MsgBox t.Partner.Name & "," & t.Child.Name
---
Dim t As thing
Set t = New thing
t.Child = New thing
---
Dim t As thing
Set t = New thing
Set t.Count = New thing
---
Dim t As thing
Set t = New thing
Set t.Missing = New thing
---
Dim t As thing
Set t = New thing
Set t.Child = New Collection
---
Dim t As thing
t.Count = 1
---
Dim t As thing
MsgBox t.Name
---
Dim t As thing
t.Bump x
---
Dim t As thing
Set t = New thing
t.Count = 4
MsgBox t.Twice & "," & TypeName(t)
---
Dim t As thing
Set t = New thing
Set u = t.Twin
MsgBox TypeName(u) & TypeName(t.Child) & TypeName(Nothing)
---
Dim t As thing
Set t = New thing
Set t.Sheet = ActiveSheet
Set t.Area = Range("B2:C3")
Set t.Items = New Collection
Set t.Lookup = CreateObject("Scripting.Dictionary")
t.Items.Add 1
t.Lookup("k") = 2
MsgBox TypeName(t.Sheet) & "," & TypeName(t.Area) & "," & TypeName(t.Items) & "," & TypeName(t.Lookup) & "," & t.Items.Count & "," & t.Area.Address
---
Dim t As thing
Set t = New thing
MsgBox TypeName(t.Area) & "," & TypeName(t.Sheet) & "," & TypeName(t.Items)
---
Dim c As New Collection
c.Add New thing
c(1).Name = "first"
MsgBox c(1).Name & "," & TypeName(c.Item(1))
---
Sub Show(ByVal t As thing)
    MsgBox t.Name
End Sub
||
Dim c As New Collection
c.Add New thing
c.Item(1).Name = "in collection"
Show c(1)
Show c.Item(1)
---
Sub Show(ByVal t As thing)
    MsgBox t.Name
End Sub
||
Dim a(1) As thing
Set a(1) = New thing
a(1).Name = "in array"
Show a(1)
---
Sub Show(ByVal t As thing)
End Sub
||
Show 5
---
Sub Show(ByVal t As thing)
End Sub
||
Dim c As New Collection
Show c
---
Sub Show(ByVal r As Range)
    MsgBox r.Address
End Sub
||
Show Range("A1:B2")
Show ActiveCell
Show Cells(3, 3)
---
Sub Show(ByVal s As Worksheet)
    MsgBox s.Name
End Sub
||
Show ActiveSheet
Show Worksheets(1)
Show Sheets("Sheet1")
---
Sub Show(ByVal w As Workbook)
    MsgBox TypeName(w)
End Sub
||
Show ThisWorkbook
Show ActiveWorkbook
---
MsgBox TypeName(ActiveWorkbook) & "," & TypeName(Application) & "," & TypeName(Range("A1").Font) & "," & TypeName(ActiveSheet.Sort) & "," & TypeName(Worksheets)
---
Set d = CreateObject("Scripting.Dictionary")
Dim c As New Collection
MsgBox TypeName(d) & "," & TypeName(c) & "," & TypeName(Range("A1").Value) & "," & IsObject(d) & "," & IsObject(1)
---
Dim r As Range
Set r = Range("B2:D4")
r.Value = 0
r.Cells(2, 2).Value = 5
MsgBox r.Cells(2, 2).Address & "," & r(2, 2) & "," & r.Item(1).Address & "," & r.Range("B2").Address
---
Dim r As Range
Set r = Range("B2:D4")
MsgBox r.Item(100).Address
---
Dim r As Range
Set r = Range("B2:D4")
x = r(1, 2, 3)
---
Dim r As Range
Set r = Range("B2")
MsgBox r.Range("XFD1048576").Address
---
Dim r As Range
Set r = Range("XFD1048576")
MsgBox r.Cells(2, 2).Address
---
With New thing
.Name = "with"
.Count = 2
MsgBox .Name & .Twice
End With
---
Dim t As thing
Set t = New thing
With t.Twin
.Count = 3
MsgBox .Count
End With
---
Dim t As thing
Set t = New thing
MsgBox t Is Nothing
Set t = Nothing
MsgBox t Is Nothing
---
Dim t As thing
Set t = New thing
MsgBox t.Unknown
---
Dim t As thing
Set t = New thing
t.Unknown = 1
