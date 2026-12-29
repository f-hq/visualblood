Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant, f As Variant
    a = CCur(10.5) \ 2
    b = CCur(11.5) \ 2
    c = CCur(10.5) Mod 4
    d = CCur(11.5) Mod 4
    e = CCur(1) / CCur(4)
    f = CCur(2) ^ 3
    Probe = "8|" & VarType(a) & ":" & a & "|" & b & "|" & c & "|" & d & "|" & VarType(e) & ":" & e & "|" & VarType(f) & ":" & f
End Function
