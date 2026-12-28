Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant
    a = CDec("18446744073709551615")
    b = a + CDec(1)
    c = b + CDec(1)
    d = c - b
    Probe = "8|" & CStr(VarType(a)) & "|" & CStr(a) & "|" & CStr(b) & "|" & CStr(c) & "|" & CStr(d)
End Function
