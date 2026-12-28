Option Explicit
Dim a, b, c, d
a = Split("a,b,c,d", ",", 2)
b = Split("a,b,c", ",", 0)
c = Split("", ",")
d = Split("one", ",")
WScript.Echo UBound(a) & ":" & Join(a, "|")
WScript.Echo UBound(b) & ":[" & Join(b, "|") & "]"
WScript.Echo UBound(c) & ":[" & Join(c, "|") & "]"
WScript.Echo UBound(d) & ":" & Join(d, "")
WScript.Echo StrReverse("abc123") & "|[" & Space(3) & "]|" & String(4, 65)
