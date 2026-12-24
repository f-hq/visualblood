Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim items(-2 To 3) As Integer
    Dim v As Variant
    v = CLng(UBound(items))
    Probe = CStr(VarType(v)) & "|" & CStr(v)
End Function
