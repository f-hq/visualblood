Attribute VB_Name = "Case"
Option Explicit

Private Function Fmt(ByVal d As Date) As String
    Fmt = Year(d) & "-" & Month(d) & "-" & Day(d)
End Function

Public Function Probe() As String
    Dim d1 As Date: d1 = CDate("2024-02-29")
    Dim t1 As Date: t1 = CDate("14:30:45")
    Dim d2 As Date: d2 = DateAdd("yyyy", 1, d1)
    Dim d3 As Date: d3 = DateAdd("q", 2, DateSerial(2024, 1, 15))
    Dim dm As Long: dm = DateDiff("m", DateSerial(2024, 1, 31), DateSerial(2024, 2, 1))
    Dim dy As Long: dy = DateDiff("yyyy", DateSerial(2023, 12, 31), DateSerial(2024, 1, 1))
    Probe = "8|" & Fmt(d1) & "|" & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & "|" & Fmt(d2) & "|" & Fmt(d3) & "|" & dm & "," & dy
End Function
