Option Explicit
Function Ymd(d)
    Ymd = Year(d) & "-" & Right("0" & Month(d), 2) & "-" & Right("0" & Day(d), 2)
End Function
WScript.Echo Ymd(DateAdd("m", 1, DateSerial(2024, 1, 31))) & "|" & Ymd(DateAdd("yyyy", 1, DateSerial(2024, 2, 29)))
WScript.Echo DateDiff("yyyy", DateSerial(2024, 12, 31), DateSerial(2025, 1, 1)) & "," & DateDiff("q", DateSerial(2024, 3, 31), DateSerial(2024, 4, 1)) & "," & DatePart("y", DateSerial(2024, 3, 1)) & "," & DatePart("y", DateSerial(2025, 3, 1))
