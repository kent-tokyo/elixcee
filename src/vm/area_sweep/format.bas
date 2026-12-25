Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
With r.Font
.Bold = True
.Italic = True
.Underline = True
.Strikethrough = True
.Size = 14
.Name = "Arial"
.ColorIndex = 3
MsgBox .Bold & .Italic & .Underline & .Strikethrough & .Size & .Name & .ColorIndex & .Color
.ColorIndex = -4105
MsgBox .ColorIndex
.ColorIndex = -4142
MsgBox .ColorIndex
End With
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Font.ColorIndex = 99
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Interior.ColorIndex = 4
MsgBox r.Interior.ColorIndex & " " & r.Interior.Color
r.Interior.ColorIndex = -4142
MsgBox r.Interior.ColorIndex
r.Interior.ColorIndex = -4105
r.Interior.Color = 100
MsgBox r.Interior.Color
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Interior.ColorIndex = 99
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.IndentLevel = 3
MsgBox r.IndentLevel
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.IndentLevel = 300
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.WrapText = True
r.ShrinkToFit = True
r.MergeCells = False
r.Locked = False
r.FormulaHidden = True
MsgBox r.WrapText & r.ShrinkToFit & r.Locked & r.FormulaHidden
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
For Each h In Array(1, -4131, -4108, -4152, 5, -4130, 7, -4117)
r.HorizontalAlignment = h
s = s & r.HorizontalAlignment & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.HorizontalAlignment = 77
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
For Each v In Array(-4160, -4108, -4107, -4130, -4117)
r.VerticalAlignment = v
s = s & r.VerticalAlignment & " "
Next
MsgBox s
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.VerticalAlignment = 77
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.NumberFormat = "0.00"
MsgBox r.NumberFormat & r.Text
r.NumberFormat = "yyyy-mm-dd"
Range("A1").Value = DateSerial(2020,1,2)
MsgBox Range("A1").Text
Range("A2").NumberFormat = "@@"
Range("A2").Value = "q"
MsgBox Range("A2").Text
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Range("A1").Font.Bold = True
MsgBox IsNull(r.Font.Bold) & r.Font.Bold
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Range("A1").Interior.Color = 5
MsgBox IsNull(r.Interior.Color)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Font.Frob
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Font.Frob = 1
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Interior.Frob
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Interior.Frob = 1
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Interior.Pattern = 1
r.Interior.TintAndShade = 0.5
r.Font.TintAndShade = 0.1
MsgBox r.Interior.Pattern
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Range("A1:XFD1048576").Font.Bold = True
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Style = "Normal"
MsgBox r.Style
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Orientation = 45
MsgBox r.Orientation
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Font.Superscript = True
r.Font.Subscript = True
r.Font.FontStyle = "Bold Italic"
MsgBox r.Font.FontStyle
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.HorizontalAlignment = -4108
r.VerticalAlignment = -4108
r.Font.Color = RGB(1,2,3)
MsgBox r.Font.Color & r.HorizontalAlignment
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
With r.Characters(1,1).Font
.Bold = True
End With
