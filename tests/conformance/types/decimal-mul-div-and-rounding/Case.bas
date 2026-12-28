Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant
    a = CDec("12345678901234567890")
    b = CDec("100000000")
    c = a * b
    d = CDec("9999999999999999999999999999") / CDec(10)
    Dim r1 As Long: r1 = CLng(CDec("2.5"))
    Dim r2 As Long: r2 = CLng(CDec("3.5"))
    Dim r3 As Variant: r3 = CDec("0.1") + CDec("0.2")
    Probe = "8|" & CStr(c) & "|" & CStr(d) & "|" & CStr(r1) & "," & CStr(r2) & "|" & CStr(r3)
End Function
