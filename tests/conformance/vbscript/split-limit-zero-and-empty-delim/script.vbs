Option Explicit
Dim a0, a1, a2, a3
a0 = Split("", ",")
a1 = Split("abc", "")
a2 = Split("a,b,c", ",", 0)
a3 = Split("a,b,c,d", ",", 2)
WScript.Echo UBound(a0) & "|" & UBound(a1) & ":" & a1(0) & "|" & UBound(a2) & "|" & UBound(a3) & ":" & Join(a3, ";") & "|" & Join(a0, ",")
