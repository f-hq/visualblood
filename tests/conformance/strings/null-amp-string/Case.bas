Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    v = Null & "ok"
    Probe = CStr(VarType(v)) & "|" & CStr(v)
End Function
