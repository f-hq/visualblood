Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date: d = DateSerial(1899, 12, 29)
    Dim dt As Date: dt = d - TimeSerial(6, 0, 0)
    Dim a As String, b As String
    a = Year(d) & "-" & Month(d) & "-" & Day(d) & "|" & Year(dt) & "-" & Month(dt) & "-" & Day(dt) & " " & Hour(dt)
    b = Format(DateAdd("d", -5, DateSerial(1900, 1, 2)), "yyyy-mm-dd") & "|" & DateDiff("d", DateSerial(1899, 12, 28), DateSerial(1900, 1, 2))
    Probe = "8|" & a & "||" & b
End Function
