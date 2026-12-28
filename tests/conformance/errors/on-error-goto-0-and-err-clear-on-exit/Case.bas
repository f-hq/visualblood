Attribute VB_Name = "Case"
Option Explicit

Private Sub SubWithResumeNext()
    On Error Resume Next
    Dim x As Long: x = 1 \ 0
End Sub

Public Function Probe() As String
    On Error Resume Next
    Dim y As Long: y = 1 \ 0
    Dim e1 As Long: e1 = Err.Number
    On Error GoTo 0
    Dim e2 As Long: e2 = Err.Number
    On Error Resume Next
    y = 1 \ 0
    Dim e3 As Long: e3 = Err.Number
    On Error Resume Next
    Dim e4 As Long: e4 = Err.Number
    SubWithResumeNext
    Dim e5 As Long: e5 = Err.Number
    On Error GoTo 0
    Probe = "8|" & e1 & "," & e2 & "," & e3 & "," & e4 & "," & e5
End Function
