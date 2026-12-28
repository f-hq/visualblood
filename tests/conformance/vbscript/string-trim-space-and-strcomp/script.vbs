Option Explicit
WScript.Echo "[" & LTrim("  hi  ") & "]|[" & RTrim("  hi  ") & "]|[" & Trim("  hi  ") & "]"
WScript.Echo "[" & Space(4) & "]|[" & String(3, "Z") & "]|[" & String(3, 65) & "]"
WScript.Echo StrComp("abc", "ABC", 0) & "|" & StrComp("abc", "ABC", 1) & "|" & LCase("AbC") & "|" & UCase("AbC")
