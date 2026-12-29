Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Date, d2 As Date, d3 As Date, d4 As Date
    d1 = DateAdd("m", 1, #1/31/2024#)
    d2 = DateAdd("m", 1, #1/31/2023#)
    d3 = DateAdd("yyyy", 1, #2/29/2024#)
    d4 = DateAdd("ww", -2, #3/15/2024#)
    Dim df1 As Long, df2 As Long, df3 As Long
    df1 = DateDiff("d", #2/28/2024#, #3/1/2024#)
    df2 = DateDiff("d", #2/28/2023#, #3/1/2023#)
    df3 = DateDiff("q", #1/15/2024#, #10/1/2024#)
    Probe = "8|" & Format$(d1, "yyyy-mm-dd") & "|" & Format$(d2, "yyyy-mm-dd") & "|" & _
            Format$(d3, "yyyy-mm-dd") & "|" & Format$(d4, "yyyy-mm-dd") & "|" & df1 & "," & df2 & "," & df3
End Function
