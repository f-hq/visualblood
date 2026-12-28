Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim e1 As Long, e2 As Long, e3 As Long, e4 As Long
    Dim iMin As Integer: iMin = -32768
    Dim lMin As Long: lMin = -2147483647 - 1
    On Error Resume Next
    Err.Clear: Dim x1 As Variant: x1 = -iMin: e1 = Err.Number
    Err.Clear: Dim x2 As Variant: x2 = -lMin: e2 = Err.Number
    Err.Clear: Dim x3 As Variant: x3 = Abs(iMin): e3 = Err.Number
    Err.Clear: Dim x4 As Variant: x4 = Abs(lMin): e4 = Err.Number
    On Error GoTo 0
    Dim nb As Variant: nb = -CByte(5)
    Probe = "8|e=" & e1 & "," & e2 & "," & e3 & "," & e4 & "|nb=" & VarType(nb) & ":" & nb
End Function
