Function Show(v)
    Show = TypeName(v) & VarType(v) & ":" & v
End Function
WScript.Echo Show(1), Show(40000), Show(3000000000), Show("x"), Show(True), Show(1.5), Show(Empty)
WScript.Echo Show(32767 + 1), Show(300 * 300), Show(2147483647 + 1), Show(4 / 2), Show(7 \ 2), Show(2 ^ 3)
WScript.Echo Show("1" + "2"), Show("1" + 2), Show(1 & 2), Show("3" * "4"), Show(True + True)
WScript.Echo Show(&HFFFF), Show(&H10000), Show(&HFFFFFFFF), Show(-32768), Show(Not 1), Show(1 = 1)
WScript.Echo TypeName(Null + 1), TypeName(Null & "a"), TypeName(Nothing), VarType(Nothing), VarType(Null)
