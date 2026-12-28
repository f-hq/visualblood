Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String * 6
    LSet s = "hi"
    Dim a As String: a = "[" & s & "]"
    RSet s = "hi"
    Dim b As String: b = "[" & s & "]"
    Dim t As String: t = "abcdef"
    Mid$(t, 2, 3) = "XY"
    Probe = "8|" & a & "|" & b & "|" & t & "|" & CStr(LenB("abc"))
End Function
