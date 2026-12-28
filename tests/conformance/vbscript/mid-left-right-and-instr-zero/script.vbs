Option Explicit
WScript.Echo InStr(10, "abc", "a") & "|" & InStr(1, "abc", "") & "|" & InStr(2, "abc", "")
WScript.Echo Replace("a-b-a-b-a", "a", "X", 1, 2) & "|" & Replace("AaAa", "a", "Z", 1, -1, 1)
WScript.Echo StrReverse("VisualBlood") & "|" & String(4, 42)
