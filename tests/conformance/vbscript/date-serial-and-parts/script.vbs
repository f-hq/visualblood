Option Explicit
Dim d1, d2, d3, t1, t2
d1 = DateSerial(2026, 13, 5)
d2 = DateSerial(2026, 3, 0)
d3 = DateSerial(26, 1, 15)
t1 = TimeSerial(14, 75, 10)
t2 = TimeSerial(-1, 30, 0)
WScript.Echo Year(d1) & "-" & Month(d1) & "-" & Day(d1)
WScript.Echo Year(d2) & "-" & Month(d2) & "-" & Day(d2)
WScript.Echo Year(d3) & " " & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & " " & Hour(t2) & ":" & Minute(t2)
WScript.Echo Weekday(DateSerial(2026, 1, 4), 1) & " " & Weekday(DateSerial(2026, 1, 4), 2)
