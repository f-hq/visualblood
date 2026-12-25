Option Explicit
Dim a, b, c
a = DateSerial(2024, 1, 31)
c = DateAdd("m", 1, a)
WScript.Echo Year(c) & "-" & Month(c) & "-" & Day(c)
b = DateSerial(2025, 1, 2) + TimeSerial(1, 0, 0)
a = DateSerial(2024, 12, 31) + TimeSerial(23, 30, 0)
WScript.Echo DateDiff("yyyy", a, b) & " " & DateDiff("m", a, b) & " " & DateDiff("d", a, b) & " " & DateDiff("h", a, b) & " " & DateDiff("n", a, b)
WScript.Echo DatePart("q", b) & " " & DatePart("y", b) & " " & DatePart("w", b, 2) & " " & DatePart("ww", b, 2, 1)
