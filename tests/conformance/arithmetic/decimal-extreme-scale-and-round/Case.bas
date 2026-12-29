Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant: a = CDec("1234567890123456789012345678")
    Dim b As Variant: b = CDec("1")
    Dim c As Variant: c = a + b
    Dim d As Variant: d = CDec("1") / CDec("8")
    Dim i1 As Variant: i1 = Int(CDec("-2.5"))
    Dim f1 As Variant: f1 = Fix(CDec("-2.5"))
    Dim r1 As Variant: r1 = Round(CDec("2.5"), 0)
    Dim r2 As Variant: r2 = Round(CDec("3.5"), 0)
    Probe = "8|" & CStr(c) & "|" & CStr(d) & "|" & VarType(i1) & ":" & CStr(i1) & "|" & VarType(f1) & ":" & CStr(f1) & "|" & CStr(r1) & "," & CStr(r2)
End Function
