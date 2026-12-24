WScript.Echo CInt(0.5), CInt(1.5), CInt(2.5), CInt(-2.5), CLng(3.5), CInt("4.5")
WScript.Echo TypeName(CInt(2.5)), TypeName(CLng(1)), TypeName(CDbl("1.5")), TypeName(CStr(5)), TypeName(CBool(3))
WScript.Echo Int(-2.5), Fix(-2.5), Abs(-3), Sgn(-3), CInt(True), CLng("&H10")
On Error Resume Next
Dim n
n = CInt(40000)
WScript.Echo Err.Number, Err.Description
Err.Clear
n = CInt("z")
WScript.Echo Err.Number, Err.Description
Err.Clear
n = CStr(Null)
WScript.Echo Err.Number, Err.Description, TypeName(n)
