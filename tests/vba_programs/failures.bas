Sub S(a)
End Sub
||
S 1, 2
---
Function F(a)
  F = a
End Function
||
MsgBox F(1, 2)
---
Sub S(a, b)
End Sub
||
S 1
---
Application.Run ""
---
Application.Run "nothing"
---
Sub Plain(x)
  x = x + 1
End Sub
||
Dim n
n = 1
Plain (n + 1)
MsgBox n
---
Sub S(ByRef x)
End Sub
||
Dim n(2)
S n(1, 2)
---
Dim x
x(1) = 2
---
Type P
  n As Long
End Type
Sub Bump(ByRef v As Long)
  v = v + 1
End Sub
||
Dim a(2) As P
Dim r As P
Bump a(1).n
Bump r.n
MsgBox a(1).n & r.n
---
Sub S()
  Err.Raise 5
End Sub
||
On Error GoTo h
S
MsgBox "after"
Exit Sub
h:
MsgBox Err.Number
Resume Next
---
On Error GoTo h
Dim n As Long
If True Then
  n = 1 / 0
  MsgBox "resumed"
End If
Exit Sub
h:
MsgBox "handled"
Resume Next
---
On Error GoTo h
Dim n As Long, tries As Long
If True Then
  n = 1 / tries
  MsgBox n
End If
Exit Sub
h:
tries = tries + 1
Resume
---
On Error GoTo h
If True Then
  Err.Raise 9
End If
Exit Sub
h:
MsgBox Err.Number
Exit Sub
Resume Next
---
GoTo nowhere
---
On Error GoTo h
Err.Raise 5
h:
Resume nowhere
---
Dim t As Object
Set t = New thing
t.Missing = 1
---
Dim t As thing
t.Count = 1
---
Dim t As New thing
t.Bump 1, 2
---
Dim t As New thing
t.Count = 1
t.Child = 5
---
Dim t As New thing
Dim x
x = t.NoSuch()
---
Dim t As New thing
t.NoSuch
---
Dim t As New thing
Set t.Partner = New thing
t.Partner.Name = "p"
MsgBox t.Partner.Name
---
With Range("A1")
  .Cells(0, 0).Value = 1
End With
---
Dim c As New Collection
c.Add 1
MsgBox TypeName(c(1)) & TypeName(Nothing) & TypeName(ActiveSheet.Sort)
