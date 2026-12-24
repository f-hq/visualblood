Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant
    Dim b As Variant
    Dim n As Long
    Dim t As String
    Dim s As String
    a = 10
    b = "9"
    n = 10
    t = "10"
    s = CStr(a < b) & "," & CStr(n < b) & "," & CStr(t < b)
    b = "x"
    On Error Resume Next
    If n < b Then s = s & ",less"
    s = s & "," & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
