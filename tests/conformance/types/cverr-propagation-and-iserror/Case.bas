Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant: v = CVErr(2042)
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Dim x As Variant: x = v + 1: e1 = Err.Number: Err.Clear
    Dim s As String: s = CStr(v): e2 = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & VarType(v) & "|" & TypeName(v) & "|" & IsError(v) & "|" & CLng(v) & "|e=" & e1 & "," & e2
End Function
