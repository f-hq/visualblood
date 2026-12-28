Option Explicit
Dim src, f1, f2, s1, s2, s3
src = Array("Alpha", "beta", "ALPS", "gamma")
f1 = Filter(src, "al", True, 1)
f2 = Filter(src, "al", False, 1)
s1 = Split("", ",")
s2 = Split("aXbXc", "x", -1, 1)
s3 = Split("a,b,c,d", ",", 2)
WScript.Echo Join(f1, "/") & "|" & Join(f2, "/")
WScript.Echo UBound(s1) & "|" & Join(s2, "-") & "|" & UBound(s3) & ":" & s3(1)
