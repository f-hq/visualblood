Option Explicit
WScript.Echo Replace("aAbBaA", "a", "x", 1, -1, vbTextCompare)
WScript.Echo Replace("abcdef", "a", "X", 2)
WScript.Echo Replace("aaa", "a", "ZZ", 1, 2)
WScript.Echo InStr(1, "Hello World", "WORLD", vbTextCompare) & "|" & InStrRev("Hello World", "WORLD", -1, vbTextCompare)
WScript.Echo "[" & LTrim("  hi  ") & "]|[" & RTrim("  hi  ") & "]|[" & Trim("  hi  ") & "]"
WScript.Echo Space(3) & "|" & String(4, "ab") & "|" & String(3, 65)
