Range("A1:B2").Value = 3
Range("A1:B1").Merge
Range("A3").NumberFormat = "0.00"
Range("A3").Value = 1.5
Range("A4").Interior.Color = 255
Range("A4").Font.Bold = True
Rows(2).RowHeight = 30
Columns(2).ColumnWidth = 20
Rows(5).Font.Italic = True
Columns(5).Font.Italic = True
Range("A6").AddComment "note"
ActiveSheet.Hyperlinks.Add Anchor:=Range("A7"), Address:="https://example.com/"
Range("A8").Validation.Add Type:=1, AlertStyle:=1, Operator:=1, Formula1:="1", Formula2:="9"
Range("A9").FormatConditions.Add Type:=1, Operator:=5, Formula1:="1"
ActiveSheet.HPageBreaks.Add Before:=Range("A10")
ActiveWindow.FreezePanes = True
Range("B3").Copy
Range("C3").PasteSpecial Paste:=xlPasteFormats
Range("A11").Characters(1, 1).Font.Bold = True
Rows(12).Group
ActiveSheet.Copy After:=Sheets(1)
MsgBox Sheets.Count
MsgBox Sheets(2).Name
MsgBox Sheets(2).Range("A3").NumberFormat & "," & Sheets(2).Rows(2).RowHeight & "," & Sheets(2).Columns(2).ColumnWidth
Sheets(2).Name = "Renamed"
MsgBox Sheets("Renamed").Range("A3").Value
Sheets("Renamed").Move Before:=Sheets(1)
MsgBox Sheets(1).Name
Sheets("Renamed").Delete
MsgBox Sheets.Count
---
Range("A1:C1").Value = Array("x", "y", "z")
Range("A2:C4").Value = 1
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C4"), , 1)
lo.Name = "T1"
Range("E1").Formula = "=SUM(T1[[x]:[y]])"
Range("E2").Formula = "=COUNTA(T1[[#Headers],[x]:[z]])"
Range("E3").Formula = "=SUM(T1[[#Data],[y]])"
Range("E5").Formula = "=ROWS(T1[#All])"
ActiveWorkbook.Names.Add Name:="Block", RefersTo:="=Sheet1!$A$2:$C$4"
Range("A6").AddComment "note"
ActiveSheet.Hyperlinks.Add Anchor:=Range("A7"), Address:="https://example.com/"
Range("A8").Validation.Add Type:=1, AlertStyle:=1, Operator:=1, Formula1:="1", Formula2:="9"
Range("A9").FormatConditions.Add Type:=1, Operator:=5, Formula1:="1"
ActiveSheet.HPageBreaks.Add Before:=Range("A10")
Range("A11:B12").Merge
Rows(3).Insert
MsgBox lo.Range.Address & " " & Range("E1").Value
Columns(2).Insert
MsgBox lo.Range.Address & " " & Range("F1").Value
Columns(2).Delete
Rows(3).Delete
MsgBox lo.Range.Address & " " & Range("E1").Value
Range("A2:C2").Insert Shift:=-4121
Range("A2:C2").Delete Shift:=-4162
MsgBox lo.Range.Address & " " & Range("E1").Value
lo.Unlist
MsgBox Range("A1").Value
