Option Explicit
Dim d, t, neg
d = DateSerial(2024, 2, 29)
t = TimeSerial(14, 30, 45)
neg = CDate(-1.25)
WScript.Echo Year(d) & "-" & Month(d) & "-" & Day(d) & "|" & Hour(t) & ":" & Minute(t) & ":" & Second(t)
WScript.Echo Year(neg) & "-" & Month(neg) & "-" & Day(neg) & " " & Hour(neg) & ":" & Minute(neg)
WScript.Echo IsDate("2024-02-29") & "|" & IsDate("not-a-date") & "|" & Weekday(d)
