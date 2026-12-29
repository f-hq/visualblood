Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c1 As Variant: c1 = Round(CCur(1.25), 1)
    Dim c2 As Variant: c2 = Round(CCur(1.35), 1)
    Dim c3 As Variant: c3 = Round(CCur(-2.5), 0)
    Dim d1 As Variant: d1 = Round(CDec("1.25"), 1)
    Dim d2 As Variant: d2 = Round(CDec("1.35"), 1)
    Dim d3 As Variant: d3 = Round(CDec("-3.5"), 0)
    Dim d4 As Variant: d4 = Round(CDec("12345678901234567890.5"))
    Probe = "8|" & c1 & ":" & VarType(c1) & "," & c2 & "," & c3 & "|" & d1 & ":" & VarType(d1) & "," & d2 & "," & d3 & "," & d4
End Function
