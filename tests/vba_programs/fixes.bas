Dim g(1, 1)
g(0, 0) = 1: g(0, 1) = 2: g(1, 0) = 3: g(1, 1) = 4
n = WorksheetFunction.MMult(g, g)
m = WorksheetFunction.MInverse(g)
t = WorksheetFunction.Transpose(g)
u = WorksheetFunction.Munit(2)
MsgBox n(1, 1) & " " & n(2, 2) & " " & Round(m(1, 1), 6) & " " & Round(m(2, 2), 6) & " " & t(1, 2) & " " & u(2, 2)
v = Application.Transpose(Array(1, 2, 3))
Range("A1:A3").Value = v
MsgBox LBound(v, 1) & UBound(v, 1) & UBound(v, 2) & " " & Range("A3").Value
w = WorksheetFunction.Transpose(v)
MsgBox UBound(w) & " " & w(3)
---
With WorksheetFunction
  x = .Max(1, 5) + .Min(2, 3)
  With Range("A1")
    .Value = x
  End With
  MsgBox .Sum(Range("A1"), 1) & " " & Round(.Pi, 2)
End With
With Application.WorksheetFunction
  MsgBox .Concat(Array("a", "b"))
End With
Range("B1").Formula = "=CONCAT({1,2,3},""x"")"
MsgBox Range("B1").Value
---
Type P
  inner(2) As Long
  g(1 To 2, -1 To 0) As String
End Type
Dim m As P
||
Dim q As P, r As P
q.inner(1) = 3
r = q
r.inner(1) = 9
MsgBox q.inner(1) & " " & r.inner(1) & " " & q.inner(0) & " " & UBound(q.inner)
q.g(2, 0) = "x"
MsgBox q.g(2, 0) & "|" & q.g(1, -1) & "|"
m.inner(2) = 5
MsgBox m.inner(2) + 1
q.inner(7) = 1
---
Dim c As New Collection
Dim t As New thing
t.Name = "z"
t.Count = 2
c.Add t, "key"
MsgBox c(1).Name & c(1).Twice & c.Item(1).Name
c(1).Name = "w"
c("key").Count = 5
MsgBox t.Name & t.Count
