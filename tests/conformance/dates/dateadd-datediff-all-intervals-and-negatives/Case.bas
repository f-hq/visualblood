Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date: d = DateSerial(2024, 3, 15) + TimeSerial(10, 20, 30)
    Dim a As String, b As String
    a = Format(DateAdd("s", -45, d), "hh:nn:ss") & "|" & Format(DateAdd("n", 90, d), "hh:nn") & "|" & Format(DateAdd("h", -15, d), "yyyy-mm-dd hh:nn")
    b = DateDiff("yyyy", #12/31/2023#, #1/1/2024#) & "|" & DateDiff("q", #3/31/2024#, #4/1/2024#) & "|" & DateDiff("m", #1/31/2024#, #2/1/2024#) & "|" & DateDiff("d", #3/1/2024#, #2/28/2024#)
    Probe = "8|" & a & "||" & b
End Function
