Option Explicit
Dim d1, d2, d3, d4
d1 = DateAdd("m", 1, DateSerial(2024, 1, 31))
d2 = DateAdd("m", 1, DateSerial(2023, 1, 31))
d3 = DateAdd("yyyy", 1, DateSerial(2024, 2, 29))
d4 = DateAdd("q", 2, DateSerial(2023, 8, 31))
WScript.Echo Year(d1) & "-" & Month(d1) & "-" & Day(d1)
WScript.Echo Year(d2) & "-" & Month(d2) & "-" & Day(d2)
WScript.Echo Year(d3) & "-" & Month(d3) & "-" & Day(d3)
WScript.Echo Year(d4) & "-" & Month(d4) & "-" & Day(d4)
