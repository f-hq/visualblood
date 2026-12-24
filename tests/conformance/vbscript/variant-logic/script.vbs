WScript.Echo TypeName(1 And 3), 1 And 3, 1 Or 2, True And False, True Xor 1, 1 Eqv 1, 1 Imp 0
WScript.Echo -7 Mod 3, 5.6 \ 2, 10 / 5 * 2, -2 ^ 2, 1 + 2 & 3, 2147483647 * 2
WScript.Echo TypeName(Null And True), Null And False, Null Or True, IsNull(Null = 1), IsEmpty(nothingYet)
Dim obj
Set obj = Nothing
WScript.Echo obj Is Nothing, IsObject(obj), Not True, Not 0
