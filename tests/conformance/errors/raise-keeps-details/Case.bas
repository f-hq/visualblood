Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    On Error Resume Next
    Err.Raise 1000, "first", "text"
    Err.Raise 1001
    s = CStr(Err.Number) & Err.Source & Err.Description & " "
    Err.Raise 9, , "other"
    s = s & CStr(Err.Number) & Err.Source & Err.Description & " "
    Err.Clear
    Err.Raise 9
    s = s & CStr(Err.Number) & Err.Description
    Probe = CStr(VarType(s)) & "|" & s
End Function
