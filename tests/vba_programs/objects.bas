MsgBox vbabort & "," & vbretry & "," & vbignore & "," & vbokonly & "," & vbokcancel & "," & vbabortretryignore & "," & vbyesnocancel & "," & vbretrycancel & "," & vbcritical & "," & vbexclamation & "," & vbinformation & "," & vbdefaultbutton3 & "," & vbsystemmodal
---
MsgBox xlsortonicon & "," & xlbottom10percent & "," & xlfiltercellcolor & "," & xlfilterfontcolor & "," & xlfiltericon & "," & xlfilterbelowaverage & "," & xlpasteformulasandnumberformats & "," & xlpastespecialoperationnone & "," & xlpastespecialoperationsubtract & "," & xlpastespecialoperationmultiply & "," & xlpastespecialoperationdivide & "," & xlpaperletter & "," & xlpaperlegal & "," & xlpapera3 & "," & xlpapera5 & "," & xlpaperb4 & "," & xlpaperb5 & "," & xldownthenover & "," & xloverthendown
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = Range("A1:B2")
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = Range("A1:B2")
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = ActiveSheet.ListObjects.Add(1, Range("A1:B3"), , 1)
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = ActiveSheet.ListObjects.Add(1, Range("A1:B3"), , 1)
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = Range("A1").FormatConditions.Add(1, 5, "1")
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = Range("A1").FormatConditions.Add(1, 5, "1")
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Range("A1:B3").AutoFilter
Set o = ActiveSheet.AutoFilter
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Range("A1:B3").AutoFilter
Set o = ActiveSheet.AutoFilter
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = ActiveSheet.Sort
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = ActiveSheet.Sort
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = New Collection
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = New Collection
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = CreateObject("Scripting.Dictionary")
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = CreateObject("Scripting.Dictionary")
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = ThisWorkbook
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = ThisWorkbook
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = Nothing
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Set o = Nothing
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Dim o As thing
Set o = New thing
MsgBox o.Range("A1").Value
---
Range("A1:B1").Value = Array("h", "i")
Range("A2:B3").Value = 1
Dim o As thing
Set o = New thing
Dim r As Range
Set r = Union(o, Range("C1"))
MsgBox r.Address
---
MsgBox Range("A1").Value
MsgBox o.Range("A1").Value
---
d = DateSerial(2024, 1, 31) + TimeSerial(22, 30, 0)
MsgBox Format(DateAdd("h", 3, d), "yyyy-mm-dd hh:nn")
MsgBox DateDiff("h", d, d + 1.5)
MsgBox DatePart("h", d) & "," & DatePart("n", d)
MsgBox Format(DateAdd("n", 45, d), "hh:nn") & "|" & Format(DateAdd("s", 30, d), "hh:nn:ss")
MsgBox WeekdayName(1) & "|" & MonthName(2, True)
---
Range("A1:A2").Value = 3
Range("B1:B2").Value = 12
Range("A1:A2").Copy
Range("B1:B2").PasteSpecial Operation:=xlPasteSpecialOperationAdd
MsgBox Range("B1").Value & "," & Range("B2").Value
---
Range("A1:A2").Value = 3
Range("B1:B2").Value = 12
Range("A1:A2").Copy
Range("B1:B2").PasteSpecial Operation:=xlPasteSpecialOperationSubtract
MsgBox Range("B1").Value & "," & Range("B2").Value
---
Range("A1:A2").Value = 3
Range("B1:B2").Value = 12
Range("A1:A2").Copy
Range("B1:B2").PasteSpecial Operation:=xlPasteSpecialOperationMultiply
MsgBox Range("B1").Value & "," & Range("B2").Value
---
Range("A1:A2").Value = 3
Range("B1:B2").Value = 12
Range("A1:A2").Copy
Range("B1:B2").PasteSpecial Operation:=xlPasteSpecialOperationDivide
MsgBox Range("B1").Value & "," & Range("B2").Value
---
Range("A1").Value = 2
Range("A1").Font.Bold = True
Range("A1").NumberFormat = "0.0"
Range("A1").AddComment "c"
Range("A1").Copy
Range("C1").PasteSpecial Paste:=xlPasteFormats
MsgBox Range("C1").Font.Bold & "|" & Range("C1").NumberFormat & "|" & Range("C1").Value
---
Range("A1").HorizontalAlignment = xlFill
MsgBox Range("A1").HorizontalAlignment
Range("A1").VerticalAlignment = xlBottom
MsgBox Range("A1").VerticalAlignment
---
Range("A1:C3").Borders(xlEdgeLeft).LineStyle = 1
Range("A1:C3").Borders(xlInsideVertical).LineStyle = 1
MsgBox Range("B2").Borders(xlEdgeLeft).LineStyle
---
MsgBox Application.DisplayAlerts & Application.ScreenUpdating & Application.EnableEvents
Application.DisplayAlerts = False
MsgBox Application.DisplayAlerts
MsgBox ThisWorkbook.Path = ""
---
x = ActiveSheet.PageSetup.PaperSize
For Each p In Array(xlPaperLetter, xlPaperLegal, xlPaperA3, xlPaperA4, xlPaperA5)
ActiveSheet.PageSetup.PaperSize = p
MsgBox ActiveSheet.PageSetup.PaperSize
Next
---
Dim a(3)
a(1) = "x"
Range("A1:D1").Value = a
MsgBox Range("B1").Value
x = Array(1, 2, 3)
Range("A2").Resize(1, 3).Value = x
MsgBox Range("C2").Value
Range("A3:A5").Value = Application.Transpose(x)
MsgBox Range("A5").Value
