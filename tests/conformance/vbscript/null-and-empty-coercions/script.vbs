Option Explicit
WScript.Echo IsNull(Null + 1) & "|" & IsNull(Null * 0) & "|" & IsNull(Null = Null) & "|" & IsNull(Null <> 1)
WScript.Echo "[" & (Null & "x") & "]|[" & (Empty & "x") & "]|" & (Empty + 5) & "|" & (Empty = 0) & "|" & (Empty = "")
WScript.Echo IsNull(Null And True) & "|" & (Null And False) & "|" & (Null Or True) & "|" & IsNull(Null Or False) & "|" & IsNull(Not Null)
Dim hit
hit = "no"
If Null Then hit = "yes"
WScript.Echo hit
