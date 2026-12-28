Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Currency, b As Currency, c As Currency
    a = CCur("0.1") + CCur("0.2")
    b = CCur("100.0005") * CCur("2")
    c = CCur(0.00005)
    Dim d As Currency: d = CCur(0.00015)
    Dim e As Currency: e = CCur(12.3456) + CCur(-0.0056)
    Dim f As Double: f = CCur(10) / CCur(4)
    Dim g As Long: g = CCur(17) \ CCur(5)
    Dim h As Long: h = CCur(17) Mod CCur(5)
    Probe = "8|" & CStr(a) & "|" & CStr(b) & "|" & CStr(c) & "|" & CStr(d) & "|" & CStr(e) & "|" & CStr(f) & "|" & g & "," & h & "|" & VarType(a) & "," & VarType(f)
End Function
