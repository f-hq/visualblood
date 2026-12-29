Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim sun As Date: sun = #1/7/2024#
    Probe = "8|" & Weekday(sun, vbSunday) & "," & Weekday(sun, vbMonday) & "|" & WeekdayName(1, False, vbSunday) & "," & WeekdayName(1, True, vbMonday) & "|" & MonthName(2, False) & "," & MonthName(2, True)
End Function
