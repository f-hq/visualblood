Option Explicit
Dim d: d = DateSerial(2024, 3, 15) + TimeSerial(10, 20, 30)
WScript.Echo Year(DateAdd("yyyy", -2, d)) & "|" & Month(DateAdd("m", 10, d)) & "|" & Day(DateAdd("d", -20, d)) & "|" & Second(DateAdd("s", -45, d))
WScript.Echo DateDiff("yyyy", #12/31/2023#, #1/1/2024#) & "|" & DateDiff("q", #3/31/2024#, #4/1/2024#) & "|" & DateDiff("m", #1/31/2024#, #2/1/2024#) & "|" & DateDiff("d", #3/1/2024#, #2/28/2024#)
WScript.Echo DatePart("q", d) & "|" & DatePart("y", d) & "|" & Month(DateSerial(2024, 13, 1)) & "|" & Day(DateSerial(2024, 3, 0)) & "|" & Hour(TimeSerial(25, 0, 0))
