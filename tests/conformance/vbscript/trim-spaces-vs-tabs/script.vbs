Option Explicit
Dim s
s = "  " & Chr(9) & "hi" & Chr(9) & "  "
WScript.Echo Len(LTrim(s)) & "|" & Len(RTrim(s)) & "|" & Len(Trim(s)) & "|" & Asc(Left(Trim(s), 1)) & "|" & Asc(Right(Trim(s), 1))
