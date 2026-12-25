Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = ws.Nothing
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = Range("A1").Frob
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = ActiveSheet.Frob
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Range("A1").Frob = 1
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ActiveSheet.Frob = 1
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = Range("A1:B2,C3").Areas.Count
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Areas(2).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.Areas(1).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Rows(9).Address
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Columns("B").Address
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Columns("!!").Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Rows().Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox ws.Columns(2).Address & ws.Rows("2:3").Address & ws.Columns("B:C").Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = ws.Columns("?").Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = ws.Rows(0).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = Intersect(1, 2)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = Intersect(r)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set z = Intersect(r, Range("E5"))
MsgBox z Is Nothing
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox Intersect(r, Range("B2:D4")).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox Union(r, Range("E5")).Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Worksheets.Add After:=5
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Worksheets.Add Before:=Worksheets("nope")
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Worksheets.Add After:=Worksheets(1)
MsgBox Worksheets.Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Worksheets.Add Count:=2
MsgBox Worksheets.Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.Rows.Count & r.Columns.Count & ws.Rows.Count & ws.Columns.Count & r.Cells.Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Borders.Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.Offset(1,1).Address & r.Resize(2,1).Address & r.Item(2,2).Address & r(4).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Offset(-5,0).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Resize(0,1).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Resize(1,0).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.End(1, 2)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.EntireRow.Address & r.EntireColumn.Address & r.CurrentRegion.Address & r.SpecialCells(11).Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set d = CreateObject("Scripting.Dictionary")
d("a") = 1
MsgBox d.Count & d.CompareMode & Join(d.Keys, ",") & Join(d.Items, ",")
x = d.Frob
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set d = CreateObject("Scripting.Dictionary")
Set d("a") = New Collection
x = d.Items
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ws.Range("A1").Copy ws.Range("E1")
MsgBox Range("E1").Value
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Copy Destination:=Range("E1")
MsgBox Range("G3").Value
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Copy 5
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Copy
Range("E1").PasteSpecial
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Cut Range("E1")
MsgBox Range("E1").Value & Range("A1").Value
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Delete
MsgBox Range("A1").Value = ""
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Insert
MsgBox Range("A4").Value
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Insert Shift:=-4121
MsgBox Range("A4").Value
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Delete Shift:=-4162
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Merge
r.UnMerge
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Frob 1, 2
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.AutoFit
r.Select
r.Activate
r.Calculate
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.FillDown
r.FillRight
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.ClearFormats
r.ClearComments
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Replace 2, 3
MsgBox Range("A1").Value
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Find(2).Address
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Name = "Tbl"
MsgBox Range("Tbl").Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Range("A1:A2,C3").Name = "Multi"
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Value2 = 3
r.Formula = "=1+1"
r.FormulaR1C1 = "=R1C1"
MsgBox r.Formula(1,1)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Range("A1").Hidden = True
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.EntireRow.Hidden = True
MsgBox r.EntireRow.Hidden
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.RowHeight = 20
r.ColumnWidth = 5
MsgBox r.RowHeight & " " & r.ColumnWidth
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set x = ws.Cells(2, 2)
MsgBox x.Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set x = ws.Cells(2, "B")
MsgBox x.Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set x = Sheets("sheet1").Cells(1,1)
MsgBox x.Address
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set x = Sheets("nope").Cells(1,1)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set x = 5
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Set x = ActiveWorkbook.Sheets(1)
MsgBox x.Name
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = ThisWorkbook.Worksheets.Count
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = Workbooks(1).Sheets(1).Name
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.Row & r.Column & r.Address(False, False) & r.Count & r.HasFormula & r.Text
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
r.Formula = "=1"
MsgBox r.HasFormula
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.Worksheet.Name & r.Parent.Name
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
x = r.Parent.Parent.Name
MsgBox x
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
MsgBox r.Cells(2,2).Value + r(1,1)
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ws.Delete
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ws.Frob 1
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
Sheets.Add
Sheets("sheet1").Delete
MsgBox Sheets.Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ws.Copy
MsgBox Sheets.Count
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ws.Move
ws.Select
ws.Activate
ws.Calculate
---
Dim ws As Worksheet
Set ws = ActiveSheet
Dim r As Range
Set r = Range("A1:C3")
r.Value = 2
ws.Name = "New"
MsgBox ws.Name
ws.Visible = False
---
Dim r As Range
Set r = Range("A1:C3")
Range("A1:C3").Calculate
MsgBox 1
---
Dim r As Range
Set r = Range("A1:C3")
r.PrintOut
r.PrintPreview
MsgBox 1
---
Dim r As Range
Set r = Range("A1:C3")
Range("A1").ShowAllData
---
Dim r As Range
Set r = Range("A1:C3")
r.ApplyFilter
---
Dim r As Range
Set r = Range("A1:C3")
r.Move
