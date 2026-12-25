s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:=">10"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter 2, ">=10", 1, "<20"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter 1, "a", 2, "b"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=1, Criteria1:=Array("a","c"), Operator:=7
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=3, Operator:=7, Criteria2:=Array(0, "1/3/2024", 1, "5/3/2023")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=3, Operator:=7, Criteria2:=Array(3, "1/3/2024", 4, "1/3/2024", 5, "1/3/2024", 2, "1/3/2024")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=3, Operator:=7, Criteria2:=Array(9, "1/3/2024")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:=2, Operator:=3
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:=50, Operator:=4
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:=2, Operator:=5
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:=2, Operator:=6
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Operator:=11, Criteria1:=1
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Operator:=8, Criteria1:=1
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=9, Criteria1:="a"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter
Range("A1:C4").AutoFilter
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:="="
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:="<>"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=1, Criteria1:="*"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter Field:=2, Criteria1:="x", Criteria2:=Array(0,"1/1/2024")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter 2, ">10"
Set f = ActiveSheet.AutoFilter
MsgBox f.Range.Address & f.FilterMode
f.ApplyFilter
f.ShowAllData
MsgBox f.FilterMode
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
MsgBox ActiveSheet.AutoFilter Is Nothing
x = ActiveSheet.AutoFilter.Range.Address
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter
x = ActiveSheet.AutoFilter

For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter
x = ActiveSheet.AutoFilter.Frob
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter
ActiveSheet.AutoFilter.Frob
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AutoFilter
ActiveSheet.AutoFilter.ShowAllData 1
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
ActiveSheet.ShowAllData
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
ActiveSheet.ListObjects.Add 1, Range("A1:C4"), , 1
ActiveSheet.ListObjects(1).ShowAutoFilter = False
Range("A1").AutoFilter 2, ">10"
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Set lo = ActiveSheet.ListObjects.Add(1, Range("A1:C4"), , 1)
lo.Range.AutoFilter 2, ">10"
MsgBox lo.AutoFilter.Range.Address
lo.AutoFilter.ApplyFilter
lo.AutoFilter.ShowAllData
lo.Range.AutoFilter 2
lo.Range.AutoFilter Field:=2, Criteria1:="a", Operator:=8
lo.Range.AutoFilter
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("E1").Value="Qty"
Range("E2").Value=">10"
Range("A1:C4").AdvancedFilter 1, Range("E1:E2")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("E1").Value="Qty"
Range("E2").Value=">10"
Range("G1:H1").Value=Array("Name","Qty")
Range("A1:C4").AdvancedFilter 2, Range("E1:E2"), Range("G1:H1")
MsgBox Range("G2").Value & Range("H3").Value
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter Action:=1, Unique:=True
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter 2, CopyToRange:=Range("G1")
MsgBox Range("I4").Text
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter 2
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter 3
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter Bogus:=1
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter 1, 5
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("A1:C4").AdvancedFilter 1,,,False,9
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("G1").Value="Nope"
Range("A1:C4").AdvancedFilter 2, , Range("G1")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("H1").Value="Qty"
Range("A1:C4").AdvancedFilter 2, , Range("G1:H1")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("G1:H1").Value=Array("Name","")
Range("A1:C4").AdvancedFilter 2, , Range("G1:I1")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("E1").Value="Nope"
Range("E2").Value="x"
Range("A1:C4").AdvancedFilter 1, Range("E1:E2")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
---
s = ""
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a", 5, DateSerial(2024,1,3))
Range("A3:C3").Value = Array("b", 15, DateSerial(2023,5,3))
Range("A4:C4").Value = Array("c", 25, DateSerial(2024,7,9))
Range("E2").Formula="=B2>10"
Range("A1:C4").AdvancedFilter 1, Range("E1:E2")
For r = 1 To 4
s = s & Rows(r).Hidden & " "
Next
MsgBox s
