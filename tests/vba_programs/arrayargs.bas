Dim a(3)
a(0) = 4: a(1) = 1: a(2) = 3: a(3) = 2
MsgBox WorksheetFunction.Sum(a) & " " & WorksheetFunction.Max(a) & " " & WorksheetFunction.Min(a) & " " & WorksheetFunction.Average(a) & " " & WorksheetFunction.Count(a) & " " & WorksheetFunction.CountA(a) & " " & WorksheetFunction.Median(a) & " " & WorksheetFunction.Product(a)
MsgBox WorksheetFunction.Large(a, 2) & " " & WorksheetFunction.Small(a, 2) & " " & WorksheetFunction.Mode(Array(1, 1, 2)) & " " & WorksheetFunction.StDev(a) & " " & WorksheetFunction.Var(a) & " " & WorksheetFunction.StDevP(a) & " " & WorksheetFunction.VarP(a)
MsgBox WorksheetFunction.Rank(3, a) & " " & WorksheetFunction.Percentile(a, 0.5) & " " & WorksheetFunction.Quartile(a, 1) & " " & WorksheetFunction.Match(3, a, 0) & " " & WorksheetFunction.Index(a, 2) & " " & WorksheetFunction.GeoMean(a) & " " & WorksheetFunction.HarMean(a)
MsgBox WorksheetFunction.AveDev(a) & " " & WorksheetFunction.DevSq(a) & " " & WorksheetFunction.SumSq(a) & " " & WorksheetFunction.Trimmean(a, 0.5) & " " & WorksheetFunction.And(True, a(0) > 0) & " " & WorksheetFunction.Or(False, False) & " " & WorksheetFunction.Gcd(a) & " " & WorksheetFunction.Lcm(a)
MsgBox WorksheetFunction.TextJoin(",", True, a)
---
Dim a
a = Array(1, 2, 3)
Dim b
b = Array(2, 4, 6)
MsgBox WorksheetFunction.Correl(a, b) & " " & WorksheetFunction.Slope(b, a) & " " & WorksheetFunction.Intercept(b, a) & " " & WorksheetFunction.Covar(a, b) & " " & WorksheetFunction.Pearson(a, b) & " " & WorksheetFunction.RSq(a, b) & " " & WorksheetFunction.Forecast(4, b, a) & " " & WorksheetFunction.SumX2MY2(a, b) & " " & WorksheetFunction.SumX2PY2(a, b) & " " & WorksheetFunction.SumXMY2(a, b)
MsgBox WorksheetFunction.NPV(0.1, a) & " " & WorksheetFunction.IRR(Array(-10, 6, 6)) & " " & WorksheetFunction.MIRR(Array(-10, 6, 6), 0.1, 0.1)
