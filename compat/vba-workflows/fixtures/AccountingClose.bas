Attribute VB_Name = "AccountingClose"
Option Explicit

' Typical month-end macros from Japanese accounting teams: totals per
' account with a Dictionary over the journal read into an array, budget
' vs actual with SUMIFS, and a department rollup.

Public Sub AggregateJournalByAccount()
    Dim ws As Worksheet, data As Variant, totals As Object
    Dim i As Long, r As Long, account As Variant

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets("仕訳")
    data = ws.Range("A1").CurrentRegion.Value
    Set totals = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(data, 1)
        account = data(i, 3)
        totals(account) = totals(account) + Nz(data(i, 5)) - Nz(data(i, 6))
    Next i

    r = 2
    With Worksheets("集計")
        .Range("A1:B1").Value = Array("勘定科目", "残高")
        For Each account In totals.Keys
            .Cells(r, 1).Value = account
            .Cells(r, 2).Value = totals(account)
            r = r + 1
        Next account
        .Range("B2:B" & r - 1).NumberFormat = "#,##0;[Red]-#,##0"
    End With
    Application.ScreenUpdating = True
End Sub

Public Sub BudgetVsActual()
    Dim journal As Worksheet, budget As Worksheet, i As Long, lastRow As Long
    Dim actual As Double, planned As Double

    Set journal = Worksheets("仕訳")
    Set budget = Worksheets("予算")
    lastRow = budget.Cells(budget.Rows.Count, 1).End(xlUp).Row
    budget.Range("D1:F1").Value = Array("1月実績", "差異", "達成率")
    For i = 2 To lastRow
        actual = WorksheetFunction.SumIfs(journal.Range("E:E"), _
            journal.Range("C:C"), budget.Cells(i, 2).Value, _
            journal.Range("D:D"), budget.Cells(i, 1).Value, _
            journal.Range("A:A"), "<=" & CLng(DateSerial(2026, 1, 31)))
        planned = budget.Cells(i, 3).Value
        budget.Cells(i, 4).Value = actual
        budget.Cells(i, 5).Value = actual - planned
        If planned <> 0 Then budget.Cells(i, 6).Value = Round(actual / planned, 3)
    Next i
End Sub

Public Sub DepartmentRollup()
    Dim data As Variant, depts As Object, i As Long, key As String, n As Long
    Dim out() As Variant, k As Variant

    data = Worksheets("仕訳").Range("A2:G13").Value
    Set depts = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(data)
        key = data(i, 4)
        If key = "" Then key = "(未設定)"
        If Not depts.Exists(key) Then depts.Add key, 0
        depts.Item(key) = depts.Item(key) + Nz(data(i, 5))
    Next i

    ReDim out(1 To depts.Count, 1 To 2)
    For Each k In depts.Keys
        n = n + 1
        out(n, 1) = k
        out(n, 2) = depts(k)
    Next k
    Worksheets("集計").Range("D1:E1").Value = Array("部門", "経費計")
    Worksheets("集計").Range("D2").Resize(depts.Count, 2).Value = out
    If MsgBox("集計が完了しました。続行しますか?", vbYesNo + vbQuestion) = vbYes Then
        Worksheets("集計").Range("D" & depts.Count + 3).Value = "確認済"
    End If
End Sub

Private Function Nz(ByVal v As Variant) As Double
    If IsEmpty(v) Then Nz = 0 Else Nz = CDbl(v)
End Function
