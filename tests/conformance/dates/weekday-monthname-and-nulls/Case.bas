Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date: d = DateSerial(2024, 10, 2) ' Wednesday
    Dim w As String: w = Weekday(d, vbSunday) & "," & Weekday(d, vbMonday) & "," & Weekday(d, vbWednesday) & "," & Weekday(d, vbSaturday)
    Dim wn As String: wn = WeekdayName(1, False, vbMonday) & "," & WeekdayName(1, True, vbMonday) & "," & WeekdayName(7, True, vbSunday)
    Dim mn As String: mn = MonthName(1, False) & "," & MonthName(2, True) & "," & MonthName(12, False)
    Dim nu As String: nu = IsNull(Weekday(Null)) & "," & IsNull(Year(Null)) & "," & IsNull(Month(Null)) & "," & IsNull(Day(Null))
    Probe = "8|" & w & "|" & wn & "|" & mn & "|" & nu
End Function
