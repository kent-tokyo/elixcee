MsgBox Format(45292, "general date")
MsgBox Format(0.5, "General Date")
MsgBox Format(45292.5, "general date")
MsgBox Format(45292, "medium date")
MsgBox Format(45292, "short date") & "|" & Format(45292, "long date")
MsgBox Format(0.5, "medium time") & "|" & Format(0.5, "short time") & "|" & Format(0.5, "long time")
MsgBox Format(1234.5, "general number") & "|" & Format(1234.5, "currency") & "|" & Format(1234.5, "fixed") & "|" & Format(1234.5, "standard")
MsgBox Format(0.25, "percent") & "|" & Format(1234.5, "scientific")
MsgBox Format(-1234.5, "currency")
MsgBox Format(1, "yes/no") & Format(0, "true/false") & Format(1, "on/off")
MsgBox Format(CCur(12.5), "0.000") & "|" & Format(True, "0") & "|" & Format("abc", "0.00")
MsgBox Format(5, "\0 0") & "|" & Format(5, """n="" 0") & "|" & Format(5, "0;(0);zero") & "|" & Format(0, "0;(0);zero")
---
MsgBox CDate("2024-03-15 1:30 PM") > CDate("2024-03-15 1:30 AM")
MsgBox Format(CDate("3/4/24"), "yyyy-mm-dd") & "|" & Format(CDate("3/4/95"), "yyyy-mm-dd")
MsgBox IsDate("13:00 PM") & IsDate("99/99/99") & IsDate("abc")
---
MsgBox Val("&HFF") & "|" & Val("&O17") & "|" & Val("&Hzz") & "|" & Val("  12 34x") & "|" & Val("-1.5e2") & "|" & Val(".5")
MsgBox Val("&HFFFF") & "|" & Val("&HFFFFFFFF")
---
Dim c As Currency
c = 12.5
MsgBox c * 2 & "|" & c + c & "|" & (c = 12.5) & "|" & (c > 12) & "|" & CBool(c) & "|" & CInt(c) & "|" & CDbl(c)
MsgBox (CCur(3) = 3) & "|" & (CDate(45292) = 45292) & "|" & (45292 = CDate(45292)) & "|" & (1.0 = 1)
---
MsgBox StrComp("a", "A") & "|" & StrComp("a", "A", vbTextCompare) & "|" & StrComp("b", "a")
MsgBox InStr(1, "ABCabc", "abc", vbTextCompare) & "|" & InStrRev("abcabc", "b") & "|" & Replace("aAaA", "a", "x", 1, -1, vbTextCompare)
---
x = CVErr(2007)
MsgBox (x = 1)
---
x = CDbl("−5")
MsgBox x
---
x = CLng("1e400")
---
x = CInt("abc")
---
x = CLng(CVErr(2042))
---
r = Application.WorksheetFunction.XLookup(2, Array(1, 2, 3), Array("a", "b", "c"))
MsgBox r
MsgBox Application.WorksheetFunction.XLookup("B*", Array("apple", "bread"), Array(1, 2), "none", 2)
MsgBox Application.WorksheetFunction.XLookup(9, Array(1, 2), Array(1, 2), "none")
MsgBox Application.WorksheetFunction.XMatch(3, Array(1, 3, 5))
MsgBox Application.WorksheetFunction.XLookup(4, Array(1, 3, 5), Array("a", "b", "c"), "", -1)
MsgBox Application.WorksheetFunction.XLookup(4, Array(1, 3, 5), Array("a", "b", "c"), "", 1)
---
x = Application.WorksheetFunction.XLookup(1, Array(1), Array(1), "", 3)
---
x = Application.WorksheetFunction.XMatch("a*", Array("ab"), 2, 2)
---
x = Application.WorksheetFunction.XLookup("a*", Array("ab"), Array(1), "", 2, 2)
