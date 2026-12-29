Option Explicit
WScript.Echo String(4, "xyz") & "|" & String(3, 65) & "|" & Len(Space(3)) & "|" & Asc("A") & "|" & Chr(65) & "|" & AscW(ChrW(&H3B1))
WScript.Echo "[" & LTrim("  hi  ") & "]|[" & RTrim("  hi  ") & "]|[" & Trim("  hi  ") & "]|[" & Trim(vbTab & "hi" & vbTab) & "]"
