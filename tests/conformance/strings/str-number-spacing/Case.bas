Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = "[" & Str$(5) & "][" & Str$(-5) & "][" & Str$(0) & "][" & Str$(1.5) & "][" & CStr(5) & "]"
    Probe = CStr(VarType(s)) & "|" & s
End Function
