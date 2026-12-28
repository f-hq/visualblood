Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, prod As Variant, quot As Variant, negv As Variant, big As Variant, ov As Variant
    a = CDec("0.1")
    b = CDec("0.2")
    c = a + b
    prod = CDec("10000000000000000000") * CDec("100000000")
    quot = CDec("10") / CDec("4")
    negv = -CDec("2.5")
    Dim ovErr As Long
    On Error Resume Next
    big = CDec("79228162514264337593543950335")
    Err.Clear
    ov = big + CDec(1)
    ovErr = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(VarType(c)) & ":" & CStr(c) & "|" & CStr(c = CDec("0.3")) & "|" & CStr(CDec("1.20") = CDec("1.2")) & "|" & CStr(VarType(prod)) & ":" & CStr(prod) & "|" & CStr(VarType(quot)) & ":" & CStr(quot) & "|" & CStr(VarType(negv)) & ":" & CStr(negv) & "|" & CStr(CDec("10") \ CDec("3")) & "|" & CStr(CDec("10") Mod CDec("3")) & "|E" & CStr(ovErr)
End Function
