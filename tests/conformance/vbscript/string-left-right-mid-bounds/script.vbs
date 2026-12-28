Option Explicit
WScript.Echo "[" & Left("abc", 0) & "]|[" & Left("abc", 10) & "]|[" & Right("abc", 0) & "]|[" & Right("abc", 10) & "]"
WScript.Echo "[" & Mid("abc", 5) & "]|[" & Mid("abc", 2, 0) & "]|[" & Mid("abc", 2, 99) & "]"
