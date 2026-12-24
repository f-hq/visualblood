Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim f As Integer
    Dim v As Variant
    f = CInt(False)
    v = Not f
    Probe = CStr(VarType(v)) & "|" & CStr(v)
End Function
