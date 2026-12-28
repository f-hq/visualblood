Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant
    a = CDec("1.50") + CDec("0.50")
    b = CDec(1) / CDec(3)
    c = CDec("10") \ CDec("3")
    Dim d As Variant, e As Variant, f As Variant, g As Variant, h As Variant
    d = CDec("10") Mod CDec("3")
    e = CDec("2") ^ CDec("3")
    f = CDec("1.25") + CCur("2.50")
    g = CDec("1.25") + 2.5#
    h = CDec("1.25") + 2.5!
    Dim m As Variant, n As Variant
    m = CDec("2.50") * CDec("4.0")
    n = CDec("10.00") / CDec("4")
    Dim s As String
    s = VarType(a) & ":" & CStr(a)
    s = s & "|" & VarType(b) & ":" & CStr(b)
    s = s & "|" & VarType(c) & ":" & CStr(c)
    s = s & "|" & VarType(d) & ":" & CStr(d)
    s = s & "|" & VarType(e) & ":" & CStr(e)
    s = s & "|" & VarType(f) & ":" & CStr(f)
    s = s & "|" & VarType(g) & ":" & CStr(g)
    s = s & "|" & VarType(h) & ":" & CStr(h)
    s = s & "|" & VarType(m) & ":" & CStr(m)
    s = s & "|" & VarType(n) & ":" & CStr(n)
    Probe = s
End Function
