Option Explicit
WScript.Echo FormatNumber(1234.567, 2) & "|" & FormatNumber(-0.5, 2, -1, -1, 0)
WScript.Echo FormatPercent(0.125, 1) & "|" & FormatPercent(-0.05, 0, -1, -1)
WScript.Echo MonthName(1) & "," & MonthName(12, True) & "|" & WeekdayName(1) & "," & WeekdayName(7, True)
