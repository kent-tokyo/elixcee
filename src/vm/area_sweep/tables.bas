Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
MsgBox lo.Name & lo.DisplayName & lo.ListRows.Count & lo.ListColumns.Count & lo.Range.Address & lo.DataBodyRange.Address & lo.HeaderRowRange.Address
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = lo.TotalsRowRange Is Nothing
MsgBox lo.TotalsRowRange Is Nothing
lo.ShowTotals = True
MsgBox lo.TotalsRowRange.Address & lo.ShowTotals
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
MsgBox lo.ListRows(1).Range.Address & lo.ListRows(2).Index & lo.ListColumns("Qty").Index & lo.ListColumns(1).Name & lo.ListColumns(2).DataBodyRange.Address & lo.ListColumns(2).Range.Address
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = lo.ListRows(9).Index
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = lo.ListColumns("zz").Index
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = lo.ListColumns(9).Name
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = lo.Frob
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = lo.ListRows.Frob
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.Frob
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.ListRows(1).Frob
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.ListRows.Add
MsgBox lo.ListRows.Count
lo.ListRows.Add 1
MsgBox lo.ListRows.Count
lo.ListRows(1).Delete
MsgBox lo.ListRows.Count
lo.ListColumns.Add
MsgBox lo.ListColumns.Count
lo.ListColumns(4).Name = "D"
lo.ListColumns(4).Delete
MsgBox lo.ListColumns.Count
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.ListRows.Add Position:=9
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.ShowTotals = True
lo.ListRows.Add
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.Resize Range("A1:C5")
MsgBox lo.Range.Address
lo.Resize 5
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.Unlist
MsgBox ActiveSheet.ListObjects.Count
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.Delete
MsgBox ActiveSheet.ListObjects.Count & Range("A1").Value
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
For Each c In lo.ListColumns
s = s & c.Name
Next
For Each r In lo.ListRows
s = s & r.Index
Next
For Each t In ActiveSheet.ListObjects
s = s & t.Name
Next
MsgBox s
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
For Each c In lo
Next
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
ActiveSheet.ListObjects.Add
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
Range("T[Qty]").Value = 1
MsgBox Range("B2").Value & Range("T[[#Headers],[Qty]]").Value & Range("T[#All]").Address & Range("T[#Data]").Address
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = Range("T[#Totals]").Address
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = Range("T[@Qty]").Address
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = Range("T[zz]").Address
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = ActiveSheet.ListObjects("no").Name
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
x = ActiveSheet.ListObjects(1).Name
MsgBox x
---
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, 1)
Range("A3:C3").Value = Array("b", 15, 2)
Dim lo As ListObject
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C3"), , 1)
lo.Name = "T"
lo.TableStyle = "TableStyleMedium2"
MsgBox lo.TableStyle
lo.ShowHeaders = True
lo.ShowTableStyleRowStripes = False
