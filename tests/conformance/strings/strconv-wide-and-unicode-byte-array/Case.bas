Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b() As Byte
    b = StrConv("Hello", vbUnicode)
    Dim s As String
    s = StrConv(b, vbFromUnicode)
    Dim p As String
    p = StrConv("hello WORLD", vbProperCase) & "|" & StrConv("aBc", vbUpperCase) & "|" & StrConv("aBc", vbLowerCase)
    Probe = "8|" & CStr(LBound(b)) & ".." & CStr(UBound(b)) & "|" & CStr(b(0)) & "," & CStr(b(1)) & "|" & s & "|" & p
End Function
