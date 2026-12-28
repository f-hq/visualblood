Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim u As String, l As String, p As String
    u = StrConv("heLLo-world 42", vbUpperCase)
    l = StrConv("heLLo-WORLD 42", vbLowerCase)
    p = StrConv("hELLO wORLD-test_one", vbProperCase)
    Dim b() As Byte, s As String
    b = StrConv("ABC", vbFromUnicode)
    s = StrConv(b, vbUnicode)
    Dim s1 As String
    s1 = "AB"
    Dim bytesInfo As String
    bytesInfo = LenB(s1) & "," & AscB(s1) & "," & AscB(MidB(s1, 3, 2)) & "," & LeftB(s1, 2) & "," & RightB(s1, 2) & "," & InStrB(1, s1, ChrB(66))
    Probe = "8|" & u & "|" & l & "|" & p & "|" & LBound(b) & ":" & UBound(b) & ":" & b(0) & "," & b(1) & "," & b(2) & ":" & s & "|" & bytesInfo
End Function
