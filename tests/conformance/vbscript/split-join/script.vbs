Dim v, r
Function E()
    E = "E" & Err.Number & " "
    Err.Clear
End Function
v = Split("a,b,,c", ",")
WScript.Echo UBound(v) & Join(v, "|") & VarType(v) & TypeName(v) & UBound(Split("")) & Split("a b c")(1)
WScript.Echo UBound(Split("a,b,c", ",", 2)) & UBound(Split("aXbxc", "x", -1, 1)) & UBound(Split("aXbxc", "x")) & Split("abc", "")(0)
WScript.Echo Join(Array("a", 1, 2.5, True, Empty), "-") & "[" & Join(Array()) & "]" & Join(Array(1, 2))
On Error Resume Next
v = Split("a", ",", -2): r = r & E
v = Split(Null): r = r & E
v = Split("a b", , 2): r = r & E
v = Join(Array(1, Null)): r = r & E
v = Join(5): r = r & E
v = Join(Array(1, Array(2))): r = r & E
WScript.Echo r
