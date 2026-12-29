Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim p1 As String: p1 = StrConv("hELLO wORLD", vbProperCase)
    Dim p2 As String: p2 = StrConv("aBc", vbUpperCase)
    Dim p3 As String: p3 = StrConv("aBc", vbLowerCase)
    Dim b() As Byte
    b = StrConv("ABC", vbFromUnicode)
    Dim s As String: s = StrConv(b, vbUnicode)
    Probe = "8|" & p1 & "|" & p2 & "|" & p3 & "|" & LBound(b) & "," & UBound(b) & "," & b(0) & "," & b(2) & "|" & s
End Function
