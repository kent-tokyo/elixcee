Dim t As thing
Set t = New thing
t.Count = 3
MsgBox t.Sum(t.Count) & "," & t.Sum(b:=1, a:=2)
---
Dim t As thing
Set t = New thing
t.Sum
---
Dim t As thing
Set t = New thing
MsgBox t.Sum(1, 2, 3)
---
Dim t As thing
Set t = New thing
t.Partner = 1
---
Dim t As thing
Set t = New thing
Set t.Partner = 1
---
Dim t As thing
Set t = New thing
Set t.Partner = New Collection
---
Dim t As thing
Set t = New thing
t.Twice = 1
---
Dim t As thing
Set t = New thing
Set t.Name = New thing
---
Dim t As thing
Set t = New thing
x = t.Partner
---
Dim c As New Collection
c.Add 1
x = c.Item(1, 2)
---
Set d = CreateObject("Scripting.Dictionary")
x = d.Item(1, 2)
---
Set d = CreateObject("Scripting.Dictionary")
d(1, 2) = 3
---
Dim x As Long
x = 1
x(1) = 2
---
Dim a()
ReDim a(2, 2)
ReDim Preserve a(3, 2)
---
x = Range("A1").FormulaR1C1(1, 2)
---
x = (a:=1)
---
x = 1 Is Nothing
---
Dim c As New Collection
c.Add 1, "k"
x = c("k") + c(1)
MsgBox x
---
Dim t(2) As thing
t(1).Name = "x"
---
Dim t(2) As thing
Set t(5) = New thing
---
Dim t(2) As thing
Set t(1) = New Collection
---
Set nothingYet(1) = New thing
---
Sub Take(ByRef t As thing)
    t.Name = "changed"
End Sub
||
Dim t As thing
Set t = New thing
Take t
MsgBox t.Name
Take New thing
