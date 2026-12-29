Option Explicit
Dim d
d = DateSerial(2024, 10, 2)
WScript.Echo Weekday(d, 1) & "," & Weekday(d, 2) & "|" & WeekdayName(Weekday(d, 1), False, 1) & "," & WeekdayName(Weekday(d, 1), True, 1) & "|" & MonthName(Month(d), False) & "," & MonthName(Month(d), True) & "|" & DatePart("q", d) & "," & DatePart("y", d)
