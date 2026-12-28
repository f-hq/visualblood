Attribute VB_Name = "Case"
Option Explicit

Private Function Iso(ByVal d As Date) As String
    Iso = Year(d) & "-" & Right$("0" & Month(d), 2) & "-" & Right$("0" & Day(d), 2)
End Function

Public Function Probe() As String
    Dim d1 As Date: d1 = DateSerial(2024, 0, 1)
    Dim d2 As Date: d2 = DateSerial(2024, 13, 0)
    Dim d3 As Date: d3 = DateSerial(2024, 2, 29)
    Dim d4 As Date: d4 = DateSerial(2023, 2, 29)
    Dim t1 As Date: t1 = TimeSerial(25, 70, 90)
    Dim wd1 As Long: wd1 = Weekday(d3, vbSunday)
    Dim wd2 As Long: wd2 = Weekday(d3, vbMonday)
    Probe = "8|" & Iso(d1) & "|" & Iso(d2) & "|" & Iso(d3) & "|" & Iso(d4) & "|" & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & "|wd=" & wd1 & "," & wd2
End Function
