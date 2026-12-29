Option Explicit
Dim sat, sun, mon
sat = DateSerial(2024, 1, 6)
sun = DateSerial(2024, 1, 7)
mon = DateSerial(2024, 1, 8)
WScript.Echo DateDiff("w", sat, mon) & "|" & DateDiff("ww", sat, sun, vbSunday) & "|" & DateDiff("ww", sat, sun, vbMonday) & "|" & DateDiff("ww", sun, mon, vbMonday)
WScript.Echo DatePart("ww", DateSerial(2024, 1, 1), vbMonday, vbFirstFourDays)
