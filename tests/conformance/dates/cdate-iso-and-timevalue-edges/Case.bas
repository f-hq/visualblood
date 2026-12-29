Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Date: d1 = CDate("2024-02-29")
    Dim t1 As Date: t1 = TimeValue("2:30:45 PM")
    Dim d2 As Date: d2 = DateValue("Feb 29, 2024")
    Dim epoch As Double: epoch = CDbl(DateSerial(1899, 12, 30))
    Probe = "8|" & Year(d1) & "-" & Month(d1) & "-" & Day(d1) & "|" & _
            Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & "|" & _
            (d1 = d2) & "|" & epoch & "|" & DatePart("w", d1, vbMonday)
End Function
