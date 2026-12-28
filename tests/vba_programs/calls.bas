Sub Inc(ByRef n As Long)
    n = n + 1
End Sub
||
Dim a(2) As Long
a(1) = 5
Inc a(1)
Call Inc(a(2))
MsgBox a(0) & "," & a(1) & "," & a(2)
---
Sub Inc(ByRef n As Long)
    n = n + 1
End Sub
||
Dim x As Long
x = 3
Inc x + 1
MsgBox x
---
Sub Fill(ByRef values() As Long)
    values(0) = 9
End Sub
||
Dim a(1) As Long
Fill a
MsgBox a(0)
---
Sub Fill(ByRef values() As Long)
End Sub
||
Dim x As Long
Fill x
---
Type Point
    X As Long
    Y As Long
End Type
Sub Move1(ByRef p As Point)
    p.X = p.X + 1
End Sub
Sub Inc7(ByRef n As Long)
    n = n + 100
End Sub
||
Dim p As Point
Move1 p
Inc7 p.Y
MsgBox p.X & "," & p.Y
---
Type Point
    X As Long
End Type
Sub Inc7(ByRef n As Long)
    n = n + 1
End Sub
||
Dim pts(2) As Point
Inc7 pts(1).X
Inc7 pts(1).X
MsgBox pts(1).X
---
Type Point
    X As Long
End Type
Sub Move1(ByRef p As Point)
    p.X = p.X + 1
End Sub
||
Dim pts(2) As Point
Move1 pts(2)
MsgBox pts(2).X
---
Type Inner
    V As Long
End Type
Type Outer
    I As Inner
End Type
Dim o As Outer
Sub Inc7(ByRef n As Long)
    n = n + 7
End Sub
||
Inc7 o.I.V
MsgBox o.I.V
---
Type Point
    X As Long
End Type
Sub Inc7(ByRef n As Long)
    n = n + 1
End Sub
||
Dim p As Point
Inc7 p.Z
---
Sub Inc7(ByRef n As Long)
    n = n + 1
End Sub
||
Dim p As Long
Inc7 p.X
---
Type Point
    X As Long
End Type
Sub Inc7(ByRef n As Long)
    n = n + 1
End Sub
||
Dim pts(2) As Point
Inc7 pts(5).X
---
Sub Inc7(ByRef n As Long)
    n = n + 1
End Sub
||
Dim a(2) As Long
Inc7 a(9)
---
Sub Set3(ByRef v As Variant)
    v = 3
End Sub
||
Dim a(1)
Set3 a(1)
MsgBox a(1)
---
Sub Two(a, b)
End Sub
||
Two 1
---
Sub Two(a, b)
End Sub
||
Two 1, 2, 3
---
Function Sq(ByVal n As Long) As Long
    Sq = n * n
End Function
||
MsgBox Sq(n:=4)
MsgBox Sq(m:=4)
---
Function Add3(a, Optional b = 2, Optional c = 3) As Long
    Add3 = a * 100 + b * 10 + c
End Function
||
MsgBox Add3(1) & "," & Add3(1, , 9) & "," & Add3(c:=7, a:=5)
---
Function Total(ParamArray items()) As Long
    Dim v
    For Each v In items
        Total = Total + v
    Next
End Function
||
MsgBox Total() & "," & Total(1, 2, 3)
---
Function Make() As Object
    Make = 1
End Function
||
Dim o As Object
Set o = Make()
---
Function Make() As thing
    Set Make = New thing
    Make.Name = "made"
End Function
||
MsgBox Make().Name
---
GoTo nowhere
---
On Error GoTo nowhere
x = 1 / 0
---
On Error GoTo handler
x = 1 / 0
Exit Sub
handler:
Resume nowhere
---
Static s As Long, t As Long
s = s + 1
t = t + 2
MsgBox s & "," & t
---
Sub Count1()
    Static n As Long, words(2) As String
    n = n + 1
    words(1) = words(1) & "x"
    MsgBox n & words(1)
End Sub
||
Count1
Count1
---
Property Get Answer() As Long
    Answer = 42
End Property
Sub Inc7(ByRef n As Long)
    n = n + 1
    MsgBox n
End Sub
||
Inc7 Answer
---
Dim t As thing
Set t = New thing
Dim x As Long
x = 1
t.Bump x
MsgBox x & "," & t.Count
---
Dim t As thing
Set t = New thing
Dim a(1) As Long
t.Bump a(1)
MsgBox a(1)
---
Dim t As thing
Set t = New thing
t.Count = 5
t.Bump t.Count
MsgBox t.Count
---
Dim t As thing
Set t = New thing
MsgBox t.Sum(1) & "," & t.Sum(1, 2)
---
Dim t As thing
Set t = New thing
t.Bump
---
Dim t As thing
Set t = New thing
t.Missing 1
