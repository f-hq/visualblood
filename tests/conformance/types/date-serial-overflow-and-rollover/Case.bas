Attribute VB_Name = "Case"
Option Explicit
Private Function IsoD(ByVal d As Date) As String
    IsoD = CStr(Year(d)) & "-" & Right$("0" & CStr(Month(d)), 2) & "-" & Right$("0" & CStr(Day(d)), 2)
End Function

Public Function Probe() As String
    Dim d1 As Date, d2 As Date, d3 As Date, d4 As Date, d5 As Date
    d1 = DateSerial(2024, 2, 29)
    d2 = DateSerial(2024, 13, 1)
    d3 = DateSerial(2024, 1, 0)
    d4 = DateAdd("m", 1, DateSerial(2024, 1, 31))
    d5 = DateAdd("m", 1, DateSerial(2023, 1, 31))
    Dim t As Date: t = TimeSerial(25, 30, 0)
    Probe = "8|" & IsoD(d1) & "|" & IsoD(d2) & "|" & IsoD(d3) & "|" & _
            IsoD(d4) & "|" & IsoD(d5) & "|" & CStr(CLng(Int(CDbl(t)))) & ":" & CStr(Hour(t)) & ":" & CStr(Minute(t))
End Function
