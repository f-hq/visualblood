VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ArrHolder"
Option Explicit

Private vals(1 To 3) As Long

Private Sub Class_Initialize()
    vals(1) = 10
    vals(2) = 20
    vals(3) = 30
End Sub

Public Property Get Items() As Long()
    Items = vals
End Property

Public Function MakeNames() As String()
    Dim s(0 To 1) As String
    s(0) = "alpha"
    s(1) = "beta"
    MakeNames = s
End Function
