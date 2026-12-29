Option Explicit
WScript.Echo Chr(65) & "," & Asc("ABC") & "," & Left("ab", 10) & "," & Right("ab", 10) & "," & Len(Mid("abc", 10, 2))
WScript.Echo IsNull(Left(Null, 2)) & "," & IsNull(Right(Null, 2)) & "," & IsNull(Mid(Null, 1, 1)) & "," & IsNull(Len(Null))
