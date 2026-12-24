Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    v = 5 Xor 3
    Probe = CStr(VarType(v)) & "|" & CStr(v)
End Function
