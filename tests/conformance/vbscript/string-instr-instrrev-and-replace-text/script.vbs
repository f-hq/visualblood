Option Explicit
WScript.Echo InStr(1, "AbCabc", "bc", 1) & "|" & InStr(1, "AbCabc", "bc", 0) & "|" & _
             InStrRev("ababa", "ba", -1, 0) & "|" & _
             Replace("aAaAa", "a", "x", 2, 2, 1) & "|" & _
             StrComp("abc", "ABC", 1) & "|" & StrComp("abc", "ABC", 0) & "|" & StrReverse("stressed")
