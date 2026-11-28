Attribute VB_Name = "OracleBootstrap"
' VBA oracle bootstrap for compat/oracle-excel-mac (see README.md, "VBA oracle").
'
' AppleScript cannot add VBA code to a workbook, but VBA can add code to its
' own project. runner.py calls Bootstrap through `run VB macro` with one case's
' source. Bootstrap adds that source as a new module together with a harness,
' runs the harness, and packs the outcome into _oracle!A1 as text, which the
' runner reads back.
'
' The harness traps runtime errors inside the injected module, in the same VBA
' call chain as the scenario. A runtime error that escaped to Application.Run
' would stop in the VBE debugger and block every later Apple Event.
'
' Needs: Excel > Preferences > Security > Trust access to the VBA project
' object model, and a host workbook that holds this module plus two sheets
' named Sheet1 (the scenario's active sheet) and _oracle.
Option Explicit


Private Function Sep(ByVal code As Long) As String
    Sep = Chr$(code)
End Function

Private Function ValueText(ByVal v As Variant, ByVal c As Range) As String
    Select Case VarType(v)
        Case vbBoolean
            If v Then ValueText = "TRUE" Else ValueText = "FALSE"
        Case vbDate
            ValueText = Trim$(Str$(CDbl(v)))
        Case vbDouble, vbSingle, vbCurrency, vbInteger, vbLong, vbDecimal, vbByte
            ValueText = Trim$(Str$(CDbl(v)))
        Case vbError
            ValueText = c.Text
        Case Else
            ValueText = CStr(v)
    End Select
End Function

Private Sub RemoveInjected()
    Dim i As Long
    For i = ThisWorkbook.VBProject.VBComponents.Count To 1 Step -1
        With ThisWorkbook.VBProject.VBComponents(i)
            If Left$(.Name, 9) = "OracleInj" Then ThisWorkbook.VBProject.VBComponents.Remove ThisWorkbook.VBProject.VBComponents(i)
        End With
    Next i
End Sub

Public Sub Bootstrap(ByVal vbaSource As String)
    Dim out As Worksheet, target As Worksheet, comp As Object
    Dim packed As String, c As Range, modName As String
    Static counter As Long

    Set out = ThisWorkbook.Worksheets("_oracle")
    Set target = ThisWorkbook.Worksheets("Sheet1")
    out.Cells.Clear
    out.Columns(1).NumberFormat = "@"
    target.Cells.Clear
    target.Activate
    out.Range("A1").Value = "STARTED"

    On Error GoTo InjectFailed
    RemoveInjected
    counter = counter + 1
    modName = "OracleInj" & Format$(Timer * 100, "0") & "_" & counter
    Set comp = ThisWorkbook.VBProject.VBComponents.Add(1)
    comp.Name = modName
    comp.CodeModule.AddFromString vbaSource & vbLf & _
        "Public Sub OracleHarness()" & vbLf & _
        "    On Error GoTo OracleHarnessFailed" & vbLf & _
        "    Scenario" & vbLf & _
        "    ThisWorkbook.Worksheets(""_oracle"").Range(""D1"").Value = ""OK""" & vbLf & _
        "    Exit Sub" & vbLf & _
        "OracleHarnessFailed:" & vbLf & _
        "    With ThisWorkbook.Worksheets(""_oracle"")" & vbLf & _
        "        .Range(""D1"").Value = ""ERROR""" & vbLf & _
        "        .Range(""E1"").Value = Err.Number" & vbLf & _
        "        .Range(""F1"").Value = Err.Description" & vbLf & _
        "    End With" & vbLf & _
        "End Sub" & vbLf
    On Error GoTo RunFailed
    Application.Run "'" & ThisWorkbook.Name & "'!" & modName & ".OracleHarness"
    On Error GoTo 0

    packed = "RAN" & Sep(31) & out.Range("D1").Value & Sep(31) & out.Range("E1").Value & Sep(31) & out.Range("F1").Value
    If Application.WorksheetFunction.CountA(target.Cells) > 0 Then
        For Each c In target.UsedRange.Cells
            If Not IsEmpty(c.Value) Then
                packed = packed & Sep(30) & c.Address(False, False) & Sep(31) & TypeName(c.Value) & Sep(31) & ValueText(c.Value, c)
            End If
        Next c
    End If
    out.Range("A1").Value = packed
    Exit Sub

InjectFailed:
    out.Range("A1").Value = "INJECT_FAILED" & Sep(31) & Sep(31) & Err.Number & Sep(31) & Err.Description
    Exit Sub
RunFailed:
    out.Range("A1").Value = "RUN_FAILED" & Sep(31) & Sep(31) & Err.Number & Sep(31) & Err.Description
End Sub

Public Sub PingOracle()
    ThisWorkbook.Worksheets("_oracle").Range("A1").Value = "PONG"
End Sub
