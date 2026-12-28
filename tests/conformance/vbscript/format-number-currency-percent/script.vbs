Option Explicit
WScript.Echo FormatNumber(1234.567, 2) & "|" & FormatNumber(-0.5, 2, -1, -1, 0)
WScript.Echo FormatPercent(0.125, 1) & "|" & FormatPercent(1, 0)
WScript.Echo MonthName(2) & "," & MonthName(2, True) & "|" & WeekdayName(1) & "," & WeekdayName(1, True)
