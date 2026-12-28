Option Explicit
Dim v1, v2, v3, v4, v5, v6
v1 = CCur("12.3456")
v2 = CSng(1.5)
v3 = CDbl("2.25")
v4 = CByte(200)
v5 = CInt(-32768)
v6 = CLng(100000)
WScript.Echo VarType(v1) & ":" & TypeName(v1) & ":" & CStr(v1)
WScript.Echo VarType(v2) & ":" & TypeName(v2) & ":" & CStr(v2)
WScript.Echo VarType(v3) & ":" & TypeName(v3) & ":" & CStr(v3)
WScript.Echo VarType(v4) & ":" & TypeName(v4) & ":" & CStr(v4)
WScript.Echo VarType(v5) & ":" & TypeName(v5) & ":" & CStr(v5)
WScript.Echo VarType(v6) & ":" & TypeName(v6) & ":" & CStr(v6)
