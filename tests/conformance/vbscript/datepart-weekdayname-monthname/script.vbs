Option Explicit
Dim d1, d2, d3
d1 = DateSerial(2023, 12, 31)
d2 = DateSerial(2024, 1, 1)
d3 = DateSerial(2024, 7, 15)
WScript.Echo DateDiff("yyyy", d1, d2) & "," & DateDiff("q", d1, d2) & "," & DateDiff("m", d1, d2) & "," & DateDiff("d", d1, d2)
WScript.Echo DatePart("q", d3) & "," & DatePart("y", d3) & "," & DatePart("w", d3, vbSunday)
WScript.Echo WeekdayName(1, True, vbSunday) & "|" & WeekdayName(2, False, vbSunday) & "|" & MonthName(2, True) & "|" & MonthName(12, False)
