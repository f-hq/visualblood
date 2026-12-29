Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Date: d1 = DateSerial(2024, 12, 29) ' Sunday
    Dim d2 As Date: d2 = DateSerial(2024, 12, 30) ' Monday
    Dim d3 As Date: d3 = DateSerial(2025, 1, 1)   ' Wednesday
    Dim d4 As Date: d4 = DateSerial(2025, 1, 5)   ' Sunday
    Dim p1 As Long: p1 = DatePart("ww", d3, vbSunday, vbFirstJan1)
    Dim p2 As Long: p2 = DatePart("ww", d3, vbMonday, vbFirstFourDays)
    Dim p3 As Long: p3 = DatePart("ww", d3, vbMonday, vbFirstFullWeek)
    Dim p4 As Long: p4 = DatePart("ww", d4, vbSunday, vbFirstJan1)
    Dim p5 As Long: p5 = DatePart("ww", d4, vbMonday, vbFirstJan1)
    Dim df1 As Long: df1 = DateDiff("ww", d1, d2, vbSunday)
    Dim df2 As Long: df2 = DateDiff("ww", d1, d2, vbMonday)
    Dim df3 As Long: df3 = DateDiff("w", d1, d4)
    Probe = "8|" & p1 & "," & p2 & "," & p3 & "," & p4 & "," & p5 & "|" & df1 & "," & df2 & "," & df3
End Function
