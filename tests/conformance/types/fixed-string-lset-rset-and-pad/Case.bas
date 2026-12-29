Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String * 5
    s = "ab"
    Dim p1 As String: p1 = "[" & s & "]:" & Len(s)
    LSet s = "xyz"
    Dim p2 As String: p2 = "[" & s & "]"
    RSet s = "xyz"
    Dim p3 As String: p3 = "[" & s & "]"
    LSet s = "abcdefg"
    Dim p4 As String: p4 = "[" & s & "]"
    RSet s = "1234567"
    Dim p5 As String: p5 = "[" & s & "]"
    Probe = "8|" & p1 & "|" & p2 & "|" & p3 & "|" & p4 & "|" & p5
End Function
