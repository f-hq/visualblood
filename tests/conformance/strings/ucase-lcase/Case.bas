Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = UCase$("vb") & LCase$("A7")
    Probe = CStr(VarType(s)) & "|" & s
End Function
