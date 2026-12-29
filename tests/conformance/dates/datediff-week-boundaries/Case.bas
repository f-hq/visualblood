Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    ' 2024-01-06 is Saturday, 2024-01-07 is Sunday, 2024-01-08 is Monday
    Dim w1 As Long: w1 = DateDiff("w", #1/6/2024#, #1/8/2024#)
    Dim ww1 As Long: ww1 = DateDiff("ww", #1/6/2024#, #1/7/2024#, vbSunday)
    Dim ww2 As Long: ww2 = DateDiff("ww", #1/6/2024#, #1/7/2024#, vbMonday)
    Dim ww3 As Long: ww3 = DateDiff("ww", #1/7/2024#, #1/8/2024#, vbMonday)
    Dim q1 As Long: q1 = DateDiff("q", #3/31/2024#, #4/1/2024#)
    Dim dp As Long: dp = DatePart("ww", #1/1/2024#, vbMonday, vbFirstFourDays)
    Probe = "8|" & w1 & "|" & ww1 & "|" & ww2 & "|" & ww3 & "|" & q1 & "|" & dp
End Function
