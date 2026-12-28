Option Explicit
Dim d
d = DateSerial(2024, 3, 15) + TimeSerial(14, 5, 9)
WScript.Echo MonthName(3, False) & "|" & MonthName(3, True) & "|" & WeekdayName(6, False, 1) & "|" & WeekdayName(6, True, 1)
WScript.Echo DatePart("yyyy", d) & "-" & DatePart("m", d) & "-" & DatePart("d", d) & "|" & DateDiff("d", DateSerial(2024, 3, 1), d)
Dim d2
d2 = DateAdd("m", 1, DateSerial(2024, 1, 31))
WScript.Echo Year(d2) & "-" & Month(d2) & "-" & Day(d2)
WScript.Echo FormatDateTime(d, 4)
