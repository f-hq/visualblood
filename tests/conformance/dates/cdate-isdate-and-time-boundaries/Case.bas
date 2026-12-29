Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date: d = CDate("2024-03-15")
    Dim t As Date: t = TimeSerial(23, 59, 59)
    Dim lastFeb As Long: lastFeb = Day(DateSerial(2024, 3, 0))
    Probe = "8|" & IsDate("2024-02-29") & "," & IsDate("2023-02-29") & "," & IsDate(123) & "," & IsDate(Null) & "|" & Year(d) & "-" & Month(d) & "-" & Day(d) & "|" & Hour(t) & ":" & Minute(t) & ":" & Second(t) & "|" & lastFeb
End Function
