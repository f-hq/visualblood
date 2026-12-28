Option Explicit
WScript.Echo InStrRev("ababa", "ba") & "|" & InStrRev("ababa", "ba", 4) & "|" & InStrRev("ababa", "ba", 2)
WScript.Echo InStrRev("aBaBa", "BA", -1, 0) & "|" & InStrRev("aBaBa", "BA", -1, 1)
WScript.Echo InStrRev("abc", "") & "|" & InStrRev("", "a") & "|" & InStrRev("abc", "a", 10)
