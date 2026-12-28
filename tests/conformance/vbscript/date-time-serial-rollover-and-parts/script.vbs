Option Explicit
Dim d, t
d = DateSerial(2024, 13, 32)
t = TimeSerial(25, 70, 90)
WScript.Echo Year(d) & "-" & Month(d) & "-" & Day(d) & "|" & Weekday(d)
WScript.Echo Hour(t) & ":" & Minute(t) & ":" & Second(t)
WScript.Echo DatePart("q", DateSerial(2024, 10, 1)) & "," & DatePart("y", DateSerial(2024, 3, 1))
