Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = StrConv("hELLo wORLd", vbProperCase)
    Dim s2 As String: s2 = StrConv("AbC", vbUpperCase)
    Dim s3 As String: s3 = StrConv("AbC", vbLowerCase)
    Dim b() As Byte
    b = StrConv("ABC", vbFromUnicode)
    Dim back As String: back = StrConv(b, vbUnicode)
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & LBound(b) & ".." & UBound(b) & ":" & b(0) & "," & b(1) & "," & b(2) & "|" & back
End Function
