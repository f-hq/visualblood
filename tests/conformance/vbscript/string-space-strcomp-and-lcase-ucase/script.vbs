Option Explicit
WScript.Echo String(4, "ABC") & "|" & String(3, 65) & "|[" & Space(3) & "]|" & LCase("AbC123") & "|" & UCase("aBc123")
WScript.Echo StrComp("abc", "ABC", 0) & "," & StrComp("abc", "ABC", 1) & "," & IsNull(StrComp(Null, "a"))
