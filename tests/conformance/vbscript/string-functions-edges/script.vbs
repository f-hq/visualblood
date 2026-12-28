Option Explicit
WScript.Echo "[" & Space(4) & "]|[" & String(3, "ab") & "]|[" & String(3, 65) & "]"
WScript.Echo InStr(1, "AbCdAb", "ab", 0) & "," & InStr(1, "AbCdAb", "ab", 1) & "," & InStrRev("AbCdAb", "ab", -1, 1)
WScript.Echo Left("hello", 2) & "|" & Right("hello", 3) & "|" & Mid("hello", 2, 3) & "|" & Mid("hello", 3)
WScript.Echo "[" & LTrim("  hi  ") & "]|[" & RTrim("  hi  ") & "]|[" & Trim("  hi  ") & "]"
WScript.Echo UCase("Abc-1") & "|" & LCase("Abc-1") & "|" & StrComp("abc", "ABC", 0) & "," & StrComp("abc", "ABC", 1)
