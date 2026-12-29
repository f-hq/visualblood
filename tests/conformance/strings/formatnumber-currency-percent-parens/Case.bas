Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = FormatNumber(-1234.567, 2, vbFalse, vbTrue, vbTrue) & "|" & FormatNumber(0.5, 2, vbFalse) & "|" & FormatNumber(0.5, 2, vbTrue)
    b = FormatCurrency(-12.3, 2, vbTrue, vbTrue, vbTrue) & "|" & FormatPercent(0.125, 1, vbFalse, vbTrue, vbFalse) & "|" & FormatPercent(-0.125, 1, vbTrue, vbTrue, vbFalse)
    Probe = "8|" & a & "||" & b
End Function
