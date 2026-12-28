Option Explicit
Dim a, b, x
a = CCur(10.5): b = CCur(3)
x = 900000000000000.0 + 0.125
WScript.Echo (a \ b) & "|" & (a Mod b) & "|" & CCur(0.00005) & "|" & CCur(0.00015)
WScript.Echo CCur(x) & "|" & CCur(-x) & "|" & CCur(123456789012345.67)
