Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant, f As Variant
    a = CDec(10) \ CDec(3)
    b = CDec(10) Mod CDec(3)
    c = CDec(2) ^ CDec(3)
    d = CDec("10.5") \ 2
    e = CDec("11.5") \ 2
    f = CDec("11.5") Mod 4
    Probe = "8|" & VarType(a) & ":" & a & "|" & VarType(b) & ":" & b & "|" & VarType(c) & ":" & c & "|" & d & "|" & e & "|" & f
End Function
