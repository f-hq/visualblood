Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    d = DateSerial(2026, 4, 5) + TimeSerial(14, 7, 9)
    Dim r As String
    r = FormatNumber(1234.5, 2)
    r = r & "|" & FormatNumber(-0.5, 2, vbFalse, vbTrue, vbFalse)
    r = r & "|" & FormatNumber(1234.5, 1, vbUseDefault, vbUseDefault, vbFalse)
    r = r & "|" & FormatCurrency(1234.5, 2)
    r = r & "|" & FormatCurrency(-12.3, 2, vbTrue, vbFalse, vbTrue)
    r = r & "|" & FormatPercent(0.256, 1)
    r = r & "|" & FormatPercent(-0.5, 0, vbTrue, vbTrue, vbFalse)
    r = r & "|" & FormatDateTime(d, vbShortDate)
    r = r & "|" & FormatDateTime(d, vbLongDate)
    r = r & "|" & FormatDateTime(d, vbShortTime)
    r = r & "|" & FormatDateTime(d, vbLongTime)
    Probe = VarType(FormatNumber(1)) & "|" & r
End Function
