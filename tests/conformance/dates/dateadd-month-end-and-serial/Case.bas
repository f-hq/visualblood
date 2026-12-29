Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Date: d1 = DateAdd("m", 1, #1/31/2024#)
    Dim d2 As Date: d2 = DateAdd("m", 1, #1/31/2023#)
    Dim d3 As Date: d3 = DateAdd("yyyy", 1, #2/29/2024#)
    Dim d4 As Date: d4 = DateSerial(2024, 13, 0)
    Dim t1 As Date: t1 = TimeSerial(25, 70, 0)
    Probe = "8|" & Format$(d1, "yyyy-mm-dd") & "|" & Format$(d2, "yyyy-mm-dd") & "|" & Format$(d3, "yyyy-mm-dd") & "|" & Format$(d4, "yyyy-mm-dd") & "|" & Format$(t1, "hh:nn:ss") & ":" & CLng(Int(CDbl(t1)))
End Function
