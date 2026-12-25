Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Date
    Dim d2 As Date
    Dim d3 As Date
    Dim t1 As Date
    Dim t2 As Date
    d1 = DateSerial(2026, 13, 5)
    d2 = DateSerial(2026, 3, 0)
    d3 = DateSerial(26, 1, 15)
    t1 = TimeSerial(14, 75, 10)
    t2 = TimeSerial(-1, 30, 0)
    Probe = "8|" & Year(d1) & "-" & Month(d1) & "-" & Day(d1) & "|" & Year(d2) & "-" & Month(d2) & "-" & Day(d2) & "|" & Year(d3) & "|" & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & "|" & Hour(t2) & ":" & Minute(t2) & "|" & Weekday(DateSerial(2026, 1, 4), vbSunday) & "," & Weekday(DateSerial(2026, 1, 4), vbMonday)
End Function
