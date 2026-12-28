Option Explicit
Dim src, a, b, c
src = Array("Alpha", "beta", "ALPS", "gamma")
a = Filter(src, "al", True, 1)
b = Filter(src, "Al", True, 0)
c = Filter(src, "al", False, 1)
WScript.Echo Join(a, ",") & "|" & Join(b, ",") & "|" & Join(c, ",")
