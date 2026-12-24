Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = CStr(Int(-2.5)) & "," & CStr(Fix(-2.5))
    Probe = CStr(VarType(s)) & "|" & s
End Function
