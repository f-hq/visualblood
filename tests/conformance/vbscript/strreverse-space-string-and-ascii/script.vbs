Option Explicit
WScript.Echo StrReverse("abcdef") & "|" & StrReverse("") & "|" & StrReverse("12321")
WScript.Echo "[" & Space(4) & "]|" & String(5, "*") & "|" & String(3, 65)
WScript.Echo Asc("A") & "," & Chr(66) & "," & UCase("aBc123") & "," & LCase("aBc123")
