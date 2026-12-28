Option Explicit
WScript.Echo FormatNumber(1234.567, 2) & "|" & FormatNumber(-5, 2, -1, -1) & "|" & FormatNumber(0.5, 2, 0)
WScript.Echo FormatPercent(0.125, 1) & "|" & FormatPercent(-0.25, 0, -1, -1)
