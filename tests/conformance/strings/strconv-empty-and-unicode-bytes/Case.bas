Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b0() As Byte: b0 = StrConv("", vbFromUnicode)
    Dim b1() As Byte: b1 = StrConv("AB", vbFromUnicode)
    Dim u1 As String: u1 = StrConv(b1, vbUnicode)
    Dim odd(0 To 2) As Byte
    odd(0) = 65: odd(1) = 0: odd(2) = 66
    Dim os As String: os = odd
    Dim pc As String: pc = StrConv("hello-world foo_bar", vbProperCase)
    Probe = "8|" & LBound(b0) & ":" & UBound(b0) & "|" & LBound(b1) & ":" & UBound(b1) & ":" & b1(0) & "," & b1(1) & "|" & u1 & "|" & Len(os) & ":" & AscW(Left$(os, 1)) & "|" & pc
End Function
