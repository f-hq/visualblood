Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim sun As Date: sun = DateSerial(2024, 3, 17)
    Dim i As Long, s1 As String, s2 As String
    For i = 1 To 7
        If i > 1 Then s1 = s1 & ","
        s1 = s1 & Weekday(sun, i)
    Next i
    s2 = WeekdayName(1, False, vbMonday) & "|" & WeekdayName(1, True, vbMonday) & "|" & WeekdayName(7, False, vbMonday) & "|" & WeekdayName(1, False, vbSunday)
    Probe = "8|" & s1 & "||" & s2
End Function
