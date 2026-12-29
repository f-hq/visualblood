Attribute VB_Name = "Case"
Option Explicit

Private Sub Boom()
    Dim x As Long: x = 1 \ 0
End Sub

Public Function Probe() As String
    Dim e1 As Long, e2 As Long, e3 As Long
    On Error Resume Next
    Boom
    e1 = Err.Number
    Dim y As Long: y = 42
    e2 = Err.Number
    On Error GoTo 0
    e3 = Err.Number
    Probe = "8|" & e1 & "|" & e2 & "|" & e3
End Function
