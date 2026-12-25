Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    Dim diff As Variant
    diff = CDate(2.5) - CDate(1#)
    Probe = "8|" & VarType(d) & "," & TypeName(d) & "," & CDbl(#1899-12-30#) & "," & CDbl(#1899-12-31#) & "," & CDbl(#1900-01-01#) & "," & CDbl(#1899-12-29 06:00:00#) & "," & VarType(diff) & "," & CDbl(diff) & "," & CStr(#1/2/2026# < #2/1/2026#)
End Function
