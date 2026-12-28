Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String: s1 = StrConv("hello WORLD", vbProperCase)
    Dim s2 As String: s2 = StrConv("AbC", vbUpperCase) & ":" & StrConv("AbC", vbLowerCase)
    Dim n1 As String: n1 = FormatNumber(1234.5, 2, vbTrue, vbTrue, vbTrue)
    Dim n2 As String: n2 = FormatNumber(-0.5, 2, vbFalse, vbTrue, vbFalse)
    Dim n3 As String: n3 = FormatNumber(0.25, 2, vbTrue, vbFalse, vbFalse)
    Dim p1 As String: p1 = FormatPercent(0.125, 1, vbTrue, vbFalse, vbFalse)
    Dim p2 As String: p2 = FormatPercent(-0.05, 0, vbTrue, vbTrue, vbFalse)
    Probe = "8|" & s1 & "|" & s2 & "|" & n1 & "|" & n2 & "|" & n3 & "|" & p1 & "|" & p2
End Function
