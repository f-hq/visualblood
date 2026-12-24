Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    v = CInt(True)
    Probe = CStr(VarType(v)) & "|" & CStr(v)
End Function
