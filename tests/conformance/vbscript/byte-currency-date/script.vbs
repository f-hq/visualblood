Option Explicit
WScript.Echo VarType(CByte(1)) & " " & TypeName(CByte(1)) & " " & CByte(2.5) & " " & CByte(3.5) & " " & CByte(True)
WScript.Echo VarType(CCur(1)) & " " & TypeName(CCur(1)) & " " & CStr(CCur(1.23455)) & " " & CStr(CCur(1.23465)) & " " & CStr(CCur(1.2)) & " " & CStr(CCur(0))
WScript.Echo VarType(CDate("2026-12-25")) & " " & TypeName(CDate("2026-12-25")) & " " & IsDate("2026-12-25") & " " & IsDate("abc") & " " & IsDate(0) & " " & IsDate(Empty) & " " & IsDate(CDate(0))
