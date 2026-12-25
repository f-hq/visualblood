Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & IsDate("2026-12-25") & "," & IsDate("abc") & "," & IsDate(0) & "," & IsDate(Empty) & "," & IsDate(Null) & "," & IsDate(#1/2/2026#) & "," & CStr(#1899-12-30#) & "," & CStr(#2026-12-25#) & "," & CStr(#2026-12-25 14:30:05#)
End Function
