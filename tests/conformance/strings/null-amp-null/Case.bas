Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    v = Null & Null
    If IsNull(v) Then
        Probe = CStr(VarType(v)) & "|<Null>"
    Else
        Probe = CStr(VarType(v)) & "|" & CStr(v)
    End If
End Function
