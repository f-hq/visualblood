Option Explicit
Dim d1, d2
d1 = DateAdd("q", 2, DateSerial(2024, 1, 31))
d2 = DateAdd("ww", -1, DateSerial(2024, 3, 1))
WScript.Echo Year(d1) & "-" & Month(d1) & "-" & Day(d1) & "|" & Year(d2) & "-" & Month(d2) & "-" & Day(d2)
WScript.Echo DateDiff("m", DateSerial(2024, 1, 31), DateSerial(2024, 2, 1)) & "|" & DateDiff("yyyy", DateSerial(2023, 12, 31), DateSerial(2024, 1, 1)) & "|" & DateDiff("w", DateSerial(2024, 1, 1), DateSerial(2024, 1, 15))
