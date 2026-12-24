Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim e As Variant
    Dim v As Variant
    v = e + 1
    If IsEmpty(v) Then
        Probe = CStr(VarType(v)) & "|<Empty>"
    Else
        Probe = CStr(VarType(v)) & "|" & CStr(v)
    End If
End Function
