Option Explicit
WScript.Echo InStr(1, "ababa", "ba", 0) & "," & InStr(3, "ababa", "ba", 0) & "," & InStr(1, "abc", "")
WScript.Echo InStrRev("ababa", "ba", -1, 0) & "," & InStrRev("ababa", "ba", 3, 0) & "," & InStrRev("abc", "", 2)
