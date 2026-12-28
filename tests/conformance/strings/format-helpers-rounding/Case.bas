Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String, s2 As String, s3 As String, s4 As String, s5 As String, s6 As String
    s1 = FormatNumber(-0.5, 2, vbFalse, vbTrue, vbFalse)
    s2 = FormatNumber(-1234.5, 0, vbTrue, vbTrue, vbTrue)
    s3 = FormatNumber(1235.5, 0, vbTrue, vbTrue, vbTrue)
    s4 = FormatPercent(-0.005, 1, vbFalse, vbTrue, vbFalse)
    s5 = FormatCurrency(-0.5, 2, vbFalse, vbTrue, vbTrue)
    s6 = WeekdayName(1, True, vbMonday) & "|" & WeekdayName(7, False, vbMonday)
    Probe = "8|" & s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5 & "|" & s6
End Function
