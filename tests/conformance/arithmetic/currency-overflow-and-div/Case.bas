Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim a As Currency, b As Currency, c As Currency
    a = CCur("0.1"): b = CCur("0.2"): c = CCur("0.3")
    Dim eq As Boolean: eq = ((a + b) = c)
    Dim d As Double: d = CCur(1) / CCur(4)
    Dim ovf As Long
    On Error Resume Next
    Err.Clear
    Dim big As Currency: big = CCur(922337203685477#) * 2
    ovf = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(eq) & "|" & CStr(d) & "|" & CStr(CCur(17) \ CCur(5)) & "|" & CStr(CCur(17) Mod CCur(5)) & "|err=" & CStr(ovf)
End Function
