Option Explicit
Dim r1, r2, r3, r4
r1 = Replace("aaBBaaBBaa", "bb", "X", 1, 1, 1)
r2 = Replace("aaBBaaBBaa", "bb", "X", 3, -1, 1)
r3 = Replace("hello", "l", "Z", 1, 0, 0)
r4 = Replace("abc", "z", "Q", 2, -1, 0)
WScript.Echo r1 & "|" & r2 & "|" & r3 & "|" & r4
