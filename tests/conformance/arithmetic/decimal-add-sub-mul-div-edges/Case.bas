Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant
    a = CDec("0.1") + CDec("0.2")
    b = CDec("1.500") - CDec("0.50")
    c = CDec("-12.34") * CDec("100")
    d = CDec("1") / CDec("8")
    e = CDec("10") + CCur("2.5")
    Dim eq As Boolean: eq = (CDec("1.5") = CDec("1.500"))
    Probe = "8|" & VarType(a) & ":" & CStr(a) & "|" & VarType(b) & ":" & CStr(b) & "|" & VarType(c) & ":" & CStr(c) & "|" & VarType(d) & ":" & CStr(d) & "|" & VarType(e) & ":" & CStr(e) & "|" & CStr(eq)
End Function
