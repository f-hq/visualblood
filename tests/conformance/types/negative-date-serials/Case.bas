Attribute VB_Name = "Case"
Option Explicit

Private Function FmtDt(ByVal d As Date) As String
    FmtDt = Year(d) & "-" & Month(d) & "-" & Day(d) & " " & Hour(d) & ":" & Minute(d) & ":" & Second(d)
End Function

Public Function Probe() As String
    Dim s As String
    s = FmtDt(CDate(0)) & "|" & FmtDt(CDate(-0.5)) & "|" & FmtDt(CDate(-1.25)) & "|" & FmtDt(CDate(-2.75))
    s = s & "|" & CDbl(DateSerial(1899, 12, 29) + TimeSerial(6, 0, 0))
    s = s & "|" & FmtDt(#12/29/1899 6:00:00 AM#)
    Probe = s
End Function
