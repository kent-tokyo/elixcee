s = ""
For Each i In Array(1, -4115, -4118, -4119, 4, 5, 13, -4142)
For Each w In Array(1, 2, -4138, 4)
With Range("B2:C3").Borders
.LineStyle = i
.Weight = w
End With
s = s & Range("B2").Borders(7).LineStyle & "/" & Range("B2").Borders(7).Weight & " "
Next
Next
MsgBox s
---
s = ""
For i = 7 To 12
Range("B2:D4").Borders(i).LineStyle = 1
Range("B2:D4").Borders(i).Color = RGB(255,0,0)
s = s & Range("B2:D4").Borders(i).LineStyle & "," & Range("B2:D4").Borders(i).Color & " "
Next
MsgBox s
---
Range("A1").Borders(11).LineStyle = 1
Range("A1").Borders(12).LineStyle = 1
MsgBox Range("A1").Borders(11).LineStyle
---
Range("A1").Borders(5).LineStyle = 1
---
Range("A1").Borders.LineStyle = 99
---
Range("A1").Borders.Weight = 2
MsgBox Range("A1").Borders.LineStyle
Range("A1").Borders.ColorIndex = 3
MsgBox Range("A1").Borders.ColorIndex & " " & Range("A1").Borders.Color
Range("A1").Borders.ColorIndex = -4105
MsgBox Range("A1").Borders.ColorIndex
Range("A1").Borders.TintAndShade = 1
---
Range("B2").Borders.Color = 255
Range("C3").Borders.ColorIndex = 5
MsgBox Range("B2").Borders.LineStyle & Range("C3").Borders.LineStyle
Range("B2").Borders.LineStyle = -4142
MsgBox Range("B2").Borders.LineStyle & " " & Range("B2").Borders.Weight & " " & Range("B2").Borders.Color
---
Range("A1").Borders.Frob = 1
---
x = Range("A1").Borders.Frob
---
x = Range("A1").Borders.TintAndShade
MsgBox x
---
Range("B2:D4").BorderAround 1, -4138
MsgBox Range("B2").Borders(8).Weight
Range("B2:D4").BorderAround LineStyle:=-4119, ColorIndex:=3
Range("B2:D4").BorderAround Weight:=4, Color:=255
---
Range("B2:D4").BorderAround
---
Range("B2:D4").BorderAround 1, 2, 3, 4, 5
---
Range("B2:D4").BorderAround Bogus:=1
---
With Range("B2").Borders(9)
.LineStyle = 1
.Weight = -4138
MsgBox .LineStyle & .Weight & .Color & .ColorIndex
End With
---
Range("A1:A2000000").Borders.LineStyle = 1
---
ActiveSheet.Protect
Range("A1").Borders.LineStyle = 1
---
Set b = Range("A1:B2").Borders
b.LineStyle = 1
MsgBox TypeName(b) & b.Count
---
Range("A1,C3").Borders(8).LineStyle = 1
MsgBox Range("C3").Borders(8).LineStyle
