Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As Variant, c As Variant, d As Variant
    b = CByte("42")
    c = CCur("12.3456")
    d = CDate("2026-12-25")
    Probe = "8|" & VarType(b) & ":" & b & "," & VarType(c) & ":" & CStr(c) & "," & VarType(d) & ":" & CStr(CDbl(d) = 46381#)
End Function
