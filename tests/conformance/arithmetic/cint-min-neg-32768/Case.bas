Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    v = CInt(-32768)
    Probe = CStr(VarType(v)) & "|" & CStr(v)
End Function
