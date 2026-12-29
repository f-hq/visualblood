Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant
    a = CDec("0.1") + CDec("0.2")
    b = CDec("12345678901234567890") + CDec("0.12345678")
    c = CDec("10") / CDec("4")
    d = CDec("-0.00")
    Probe = "8|" & CStr(a) & "|" & VarType(a) & "|" & CStr(b) & "|" & CStr(c) & "|" & CStr(d) & "|" & CStr(Round(CDec("2.5"), 0)) & "," & CStr(Round(CDec("3.5"), 0))
End Function
