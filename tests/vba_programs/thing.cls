VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "thing"
Private pName As String
Public Count As Long
Public Child As thing
Public Sheet As Worksheet
Public Area As Range
Public Items As Collection
Public Lookup As Object

Public Property Get Name() As String
    Name = pName
End Property

Public Property Let Name(ByVal value As String)
    pName = value
End Property

Public Property Get Twice() As Long
    Twice = Count * 2
End Property

Public Property Set Partner(ByVal value As thing)
    Set Child = value
End Property

Public Property Get Partner() As thing
    Set Partner = Child
End Property

Public Sub Bump(ByRef total As Long)
    total = total + 1
    Count = Count + 1
End Sub

Public Function Twin() As thing
    Set Twin = New thing
    Twin.Name = pName
End Function

Public Function Sum(ByVal a As Long, Optional ByVal b As Long = 10) As Long
    Sum = a + b
End Function
