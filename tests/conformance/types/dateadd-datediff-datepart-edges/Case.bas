Attribute VB_Name = "Case"
Option Explicit

Private Function FmtYmd(ByVal d As Date) As String
    FmtYmd = CStr(Year(d)) & "-" & Right$("0" & CStr(Month(d)), 2) & "-" & Right$("0" & CStr(Day(d)), 2)
End Function

Public Function Probe() As String
    Dim d1 As Date: d1 = DateAdd("yyyy", 1, DateSerial(2024, 2, 29))
    Dim d2 As Date: d2 = DateAdd("m", 1, DateSerial(2024, 1, 31))
    Dim d3 As Date: d3 = DateAdd("m", 1, DateSerial(2025, 1, 31))
    Dim df1 As Long: df1 = DateDiff("yyyy", DateSerial(2024, 12, 31), DateSerial(2025, 1, 1))
    Dim df2 As Long: df2 = DateDiff("q", DateSerial(2024, 3, 31), DateSerial(2024, 4, 1))
    Dim df3 As Long: df3 = DateDiff("m", DateSerial(2024, 1, 31), DateSerial(2024, 2, 1))
    Dim dp1 As Long: dp1 = DatePart("q", DateSerial(2024, 10, 1))
    Dim dp2 As Long: dp2 = DatePart("y", DateSerial(2024, 3, 1))
    Dim dp3 As Long: dp3 = DatePart("y", DateSerial(2025, 3, 1))
    Probe = "8|" & FmtYmd(d1) & "|" & FmtYmd(d2) & "|" & FmtYmd(d3) & "|" & _
        df1 & "," & df2 & "," & df3 & "|" & dp1 & "," & dp2 & "," & dp3
End Function
