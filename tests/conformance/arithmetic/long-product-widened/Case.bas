Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim x As Long
    x = CLng(2000) * 365
    Probe = CStr(VarType(x)) & "|" & CStr(x)
End Function
