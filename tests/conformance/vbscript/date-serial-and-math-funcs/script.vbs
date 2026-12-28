Option Explicit
Dim d
d = DateSerial(2024, 3, 15)
WScript.Echo Year(d) & "-" & Month(d) & "-" & Day(d) & "|" & Weekday(d)
WScript.Echo DateDiff("d", DateSerial(2024, 1, 1), d) & "|" & DatePart("q", d)
Dim t
t = TimeSerial(14, 30, 45)
WScript.Echo Hour(t) & ":" & Minute(t) & ":" & Second(t)
WScript.Echo Abs(-12) & "|" & Sgn(-5) & "," & Sgn(0) & "," & Sgn(5) & "|" & Int(-2.3) & "," & Fix(-2.3) & "|" & Sqr(16)
