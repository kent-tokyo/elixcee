Range("A1:A3").Value = 7
Dim r As Range
Set r = Range("A1:A3").Find(7, After:=Cells(1, 1))
MsgBox r.Address
Set r = Range("A1:A3").FindNext(Cells(2, 1))
MsgBox r.Address
---
ActiveSheet.HPageBreaks.Add Range("A10")
ActiveSheet.VPageBreaks.Add Range("E1")
Rows(2).Insert
Columns(2).Insert
Rows(1).Delete
Columns(1).Delete
Rows("9:12").Delete
MsgBox "shifted"
---
MsgBox ActiveWorkbook.Worksheets("nosuch").Name
---
MsgBox ActiveWorkbook.Worksheets(9).Name
---
With Range("A1")
.NumberFormat = "0.00"
.Font.Bold = True
.Font.Color = 255
.Interior.Color = 65280
.HorizontalAlignment = -4108
.VerticalAlignment = -4160
.WrapText = True
.IndentLevel = 2
.Borders.LineStyle = 1
.Borders.Color = 16711680
.Locked = False
MsgBox .NumberFormat & .Font.Bold & .Font.Color & .Interior.Color & .HorizontalAlignment & .VerticalAlignment & .WrapText & .IndentLevel & .Locked
End With
---
Range("A1:B2").FormatConditions.AddColorScale 3
Range("A1:B2").FormatConditions.Add Type:=2, Formula1:="=A1>1"
MsgBox Range("A1:B2").FormatConditions.Count
Range("A1:B2").FormatConditions.Delete
MsgBox Range("A1:B2").FormatConditions.Count
---
Dim idx
idx = Array(1, 2)
Range("A1").Value = WorksheetFunction.Sum(WorksheetFunction.Choose(idx, 3, 4))
MsgBox Range("A1").Value
---
Range("A1").Formula = "=CHOOSE({1,2},3,4)"
Range("B1").Formula = "=LINEST({1,2,3},{1,2,3},TRUE,TRUE)"
Range("C1").Formula = "=SUM(LOGEST({1,2,4},{1,2,3}))"
MsgBox Range("C1").Value
