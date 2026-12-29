Attribute VB_Name = "Case"
Option Explicit

Private Function FmtD(ByVal d As Date) As String
    FmtD = Year(d) & "-" & Month(d) & "-" & Day(d)
End Function

Public Function Probe() As String
    Dim r1 As String: r1 = FmtD(DateAdd("m", 1, DateSerial(2024, 1, 31)))
    Dim r2 As String: r2 = FmtD(DateAdd("m", 1, DateSerial(2023, 1, 31)))
    Dim r3 As String: r3 = FmtD(DateAdd("yyyy", 1, DateSerial(2024, 2, 29)))
    Dim r4 As String: r4 = FmtD(DateAdd("q", 1, DateSerial(2024, 11, 30)))
    Dim r5 As String: r5 = FmtD(DateAdd("ww", -2, DateSerial(2024, 3, 1)))
    Dim r6 As String: r6 = FmtD(DateAdd("s", 86400, DateSerial(2024, 1, 1)))
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4 & "|" & r5 & "|" & r6
End Function
