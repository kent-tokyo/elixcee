Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.Validation.Add Type:=3, AlertStyle:=1, Operator:=1, Formula1:="a,b,c"
MsgBox r.Validation.Type & r.Validation.Formula1 & r.Validation.AlertStyle
r.Validation.Delete
x = r.Validation.Type
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.Validation.Add 1, 1, 1, "1", "10"
MsgBox r.Validation.Operator & r.Validation.Formula2
r.Validation.InCellDropdown = False
r.Validation.ErrorMessage = "m"
r.Validation.InputTitle = "t"
r.Validation.IgnoreBlank = False
MsgBox r.Validation.ErrorMessage & r.Validation.InputTitle & r.Validation.IgnoreBlank
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.Validation.Add 3
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.Validation.Modify 3, 1, 1, "z"
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.Validation.Frob
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.Validation.Frob = 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.Validation.Frob
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.Validation
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add Type:=1, Operator:=1, Formula1:="1", Formula2:="2"
r.FormatConditions.Add 1, 2, "1", "2"
r.FormatConditions.Add 1, 3, "1"
r.FormatConditions.Add 1, 4, "1"
r.FormatConditions.Add 1, 7, "1"
r.FormatConditions.Add 1, 8, "1"
MsgBox r.FormatConditions.Count
For i = 1 To r.FormatConditions.Count
s = s & r.FormatConditions(i).Operator & r.FormatConditions(i).Type & " "
Next
MsgBox s
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 2, , "=A1>0"
Set f = r.FormatConditions(1)
MsgBox f.Type & f.Formula1
f.Interior.Color = 255
f.Font.Bold = True
MsgBox f.Interior.Color & f.Font.Bold
f.StopIfTrue = True
MsgBox f.StopIfTrue & f.Priority
f.Delete
MsgBox r.FormatConditions.Count
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.AddTop10
Set f = r.FormatConditions(1)
f.TopBottom = 0
f.Rank = 3
f.Percent = True
MsgBox f.Type
f.Rank = 0
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.AddAboveAverage
r.FormatConditions(1).AboveBelow = 1
r.FormatConditions.AddUniqueValues
r.FormatConditions(2).DupeUnique = 1
r.FormatConditions.AddDatabar
r.FormatConditions(3).BarColor.Color = 3
r.FormatConditions.AddColorScale 3
r.FormatConditions.AddColorScale 2
MsgBox r.FormatConditions.Count
r.FormatConditions.Delete
MsgBox r.FormatConditions.Count
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 9, String:="a", TextOperator:=0
r.FormatConditions.Add 9, String:="a", TextOperator:=1
r.FormatConditions.Add 9, String:="a", TextOperator:=2
r.FormatConditions.Add 9, String:="a", TextOperator:=3
MsgBox r.FormatConditions(1).Type
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 9
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 1, 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 2
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 99
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.FormatConditions(9).Type
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Frob
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.FormatConditions.Frob
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 2, , "=1"
r.FormatConditions(1).AboveBelow = 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 2, , "=1"
r.FormatConditions(1).Rank = 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 2, , "=1"
r.FormatConditions(1).BarColor = 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.Add 2, , "=1"
r.FormatConditions(1).Frob = 1
r.FormatConditions(1).Frob
x = r.FormatConditions(1).Frob
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.Borders.Item(7).LineStyle
r.Borders.Item(1, 2).LineStyle = 1
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.Borders.Frob.Color
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
x = r.FormatConditions.Item(1).Type
---
Range("A1:A5").Value = 1
Dim r As Range
Set r = Range("A1:A5")
r.FormatConditions.AddTop10
x = r.FormatConditions(1).Formula1
