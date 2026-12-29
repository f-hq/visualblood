Option Explicit
WScript.Echo FormatNumber(-1234.567, 2, vbFalse, vbTrue, vbTrue) & "|" & FormatNumber(0.5, 2, vbFalse)
WScript.Echo FormatCurrency(-12.3, 2, vbTrue, vbTrue, vbTrue) & "|" & FormatPercent(0.125, 1, vbFalse, vbTrue, vbFalse)
Dim dt: dt = DateSerial(2024, 3, 5) + TimeSerial(14, 5, 9)
WScript.Echo FormatDateTime(dt, vbShortDate) & "|" & FormatDateTime(dt, vbShortTime) & "|" & FormatDateTime(dt, vbLongTime)
