Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant
    a = CDec("10.5")
    b = CDec("-10.5")
    Probe = "8|" & CStr(-a) & "|" & VarType(-a) & "|" & (a > b) & "," & (a = 10.5#) & "," & (a = CCur("10.5")) & "|" & _
            CStr(Abs(b)) & ":" & VarType(Abs(b)) & "|" & Sgn(b) & "," & Sgn(a) & "|" & _
            CStr(CDec("10") \ CDec("3")) & "," & CStr(CDec("10") Mod CDec("3"))
End Function
