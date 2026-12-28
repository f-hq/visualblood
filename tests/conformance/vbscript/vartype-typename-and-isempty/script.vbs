Option Explicit
Dim vEmpty, vNull, vObj, vArr
vNull = Null
Set vObj = Nothing
vArr = Array(1, "x")
WScript.Echo VarType(vEmpty) & ":" & TypeName(vEmpty) & ":" & IsEmpty(vEmpty)
WScript.Echo VarType(vNull) & ":" & TypeName(vNull) & ":" & IsNull(vNull)
WScript.Echo VarType(CByte(7)) & ":" & TypeName(CByte(7)) & "," & VarType(CInt(2)) & ":" & TypeName(CInt(2)) & "," & VarType(CLng(3)) & ":" & TypeName(CLng(3))
WScript.Echo VarType(CSng(1.5)) & ":" & TypeName(CSng(1.5)) & "," & VarType(CDbl(2.5)) & ":" & TypeName(CDbl(2.5)) & "," & VarType(CCur(4.25)) & ":" & TypeName(CCur(4.25))
WScript.Echo VarType(DateSerial(2024, 1, 2)) & ":" & TypeName(DateSerial(2024, 1, 2)) & ":" & IsDate(DateSerial(2024, 1, 2))
WScript.Echo VarType(vObj) & ":" & TypeName(vObj) & ":" & IsObject(vObj)
WScript.Echo VarType(vArr) & ":" & TypeName(vArr) & ":" & IsArray(vArr)
