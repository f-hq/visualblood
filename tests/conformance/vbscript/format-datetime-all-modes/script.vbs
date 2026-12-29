Option Explicit
Dim d
d = DateSerial(2024, 3, 15) + TimeSerial(14, 5, 9)
WScript.Echo FormatDateTime(d, 0)
WScript.Echo FormatDateTime(d, 1)
WScript.Echo FormatDateTime(d, 2)
WScript.Echo FormatDateTime(d, 3)
WScript.Echo FormatDateTime(d, 4)
