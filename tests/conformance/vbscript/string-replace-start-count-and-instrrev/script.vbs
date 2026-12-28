Option Explicit
WScript.Echo Replace("aaaa", "aa", "b") & "|" & Replace("aAaA", "a", "x", 2, 2, 1) & "|" & Replace("abc", "z", "x")
WScript.Echo InStrRev("ababa", "aba") & "," & InStrRev("ababa", "aba", 4) & "," & InStrRev("abc", "") & "|" & StrComp("abc", "ABC", 0) & "," & StrComp("abc", "ABC", 1)
