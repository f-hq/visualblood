Option Explicit
Function Fmt(d)
    Fmt = Year(d) & "-" & Month(d) & "-" & Day(d)
End Function
Dim d1, d2, t1
d1 = DateSerial(2024, 13, 0)
d2 = DateSerial(2024, 2, 30)
t1 = TimeSerial(25, 70, -10)
WScript.Echo Fmt(d1) & "|" & Fmt(d2) & "|" & Int(CDbl(t1)) & ":" & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1)
WScript.Echo DatePart("q", DateSerial(2024, 10, 1)) & "|" & MonthName(2, True) & "|" & WeekdayName(1, True)
