Attribute VB_Name = "Case"
Option Explicit

Private Function FmtDate(ByVal d As Date) As String
    FmtDate = Year(d) & "-" & Month(d) & "-" & Day(d)
End Function

Public Function Probe() As String
    Dim d1 As Date: d1 = DateSerial(2024, 13, 0)
    Dim d2 As Date: d2 = DateSerial(2024, 2, 30)
    Dim t1 As Date: t1 = TimeSerial(25, 70, -10)
    Dim d3 As Date: d3 = DateAdd("m", 1, DateSerial(2024, 1, 31))
    Dim dd As Long: dd = DateDiff("ww", DateSerial(2024, 1, 1), DateSerial(2024, 1, 15))
    Dim dp As Long: dp = DatePart("q", DateSerial(2024, 10, 1))
    Dim wd As Long: wd = Weekday(DateSerial(2024, 1, 1), vbMonday)
    Probe = "8|" & FmtDate(d1) & "|" & FmtDate(d2) & "|" & Int(CDbl(t1)) & ":" & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & _
        "|" & FmtDate(d3) & "|" & dd & "," & dp & "," & wd
End Function
