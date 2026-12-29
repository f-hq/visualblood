Option Explicit
WScript.Echo FormatNumber(1234.567, 2) & "|" & _
             FormatNumber(-42.5, 1, -1, -1, -1) & "|" & _
             FormatPercent(0.125, 1) & "|" & _
             FormatDateTime(TimeSerial(15, 4, 5), 4)
