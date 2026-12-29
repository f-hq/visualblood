Option Explicit
WScript.Echo InStr("ababa", "ba") & "|" & InStr(3, "ababa", "ba") & "|" & InStr(1, "AbA", "a", vbTextCompare) & "|" & InStr(10, "abc", "a")
WScript.Echo InStrRev("ababa", "ba") & "|" & InStrRev("ababa", "ba", 3) & "|" & InStrRev("AbA", "a", -1, vbTextCompare)
WScript.Echo Mid("abcdef", 3) & "|" & Mid("abcdef", 3, 2) & "|" & Left("abc", 0) & "|" & Left("abc", 10) & "|" & Right("abc", 0) & "|" & Right("abc", 10)
WScript.Echo StrComp("abc", "ABC", vbBinaryCompare) & "|" & StrComp("abc", "ABC", vbTextCompare)
