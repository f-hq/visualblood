Option Explicit
Dim d1, d2, d3, d4
d1 = DateAdd("m", 1, DateSerial(2024, 1, 31))
d2 = DateAdd("m", 1, DateSerial(2023, 1, 31))
d3 = DateAdd("yyyy", 1, DateSerial(2024, 2, 29))
d4 = TimeSerial(14, 5, 9)
WScript.Echo Year(d1) & "-" & Month(d1) & "-" & Day(d1) & "|" & _
             Year(d2) & "-" & Month(d2) & "-" & Day(d2) & "|" & _
             Year(d3) & "-" & Month(d3) & "-" & Day(d3) & "|" & _
             DateDiff("d", DateSerial(2024, 2, 28), DateSerial(2024, 3, 1)) & "|" & _
             DatePart("q", DateSerial(2024, 10, 1)) & "|" & Hour(d4) & ":" & Minute(d4) & ":" & Second(d4)
