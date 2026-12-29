Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String: a = FormatNumber(1234.567, 2, vbTrue, vbFalse, vbTrue)
    Dim b As String: b = FormatNumber(-0.5, 2, vbFalse, vbTrue, vbFalse)
    Dim c As String: c = FormatNumber(0.5, 2, vbTrue, vbFalse, vbFalse)
    Dim d As String: d = FormatPercent(0.125, 1, vbTrue, vbFalse, vbFalse)
    Dim e As String: e = FormatPercent(-0.05, 0, vbTrue, vbTrue, vbFalse)
    Probe = "8|" & a & "|" & b & "|" & c & "|" & d & "|" & e
End Function
