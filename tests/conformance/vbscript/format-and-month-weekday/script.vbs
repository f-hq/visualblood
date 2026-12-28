Option Explicit
WScript.Echo FormatNumber(1234.5, 2) & "|" & FormatNumber(-1234.5, 0, -1, -1, -1)
WScript.Echo FormatPercent(0.125, 1) & "|" & FormatCurrency(12.5, 2)
WScript.Echo MonthName(2) & "|" & MonthName(2, True) & "|" & WeekdayName(1) & "|" & WeekdayName(1, True)
WScript.Echo FormatDateTime(DateSerial(2026, 12, 25), vbShortDate) & "|" & FormatDateTime(TimeSerial(14, 30, 5), vbLongTime)
