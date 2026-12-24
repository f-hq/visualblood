Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = CStr(CInt(3.5)) & "," & CStr(Fix(3.5)) & "," & CStr(Int(3.5)) & "," & CStr(Fix(-3.5)) & "," & CStr(Int(-3.5))
    Probe = CStr(VarType(s)) & "|" & s
End Function
