Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim p1 As Variant: p1 = 0 ^ 0
    Dim p2 As Variant: p2 = (-2) ^ 3
    Dim p3 As Variant: p3 = (-2) ^ 2
    Dim p4 As Variant: p4 = -2 ^ 2
    Dim p5 As Variant: p5 = 2 ^ -3
    Dim p6 As Variant: p6 = 2 ^ 3
    Dim e1 As Long, e2 As Long, e3 As Long, tmp As Double
    On Error Resume Next
    Err.Clear: tmp = (-2) ^ 0.5: e1 = Err.Number
    Err.Clear: tmp = 0 ^ -1: e2 = Err.Number
    Err.Clear: tmp = 2 ^ 1024: e3 = Err.Number
    On Error GoTo 0
    Probe = "8|" & p1 & "," & p2 & "," & p3 & "," & p4 & "," & p5 & "|vt=" & VarType(p6) & "|e=" & e1 & "," & e2 & "," & e3
End Function
