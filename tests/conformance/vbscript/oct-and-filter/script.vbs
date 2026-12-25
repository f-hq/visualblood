Option Explicit
WScript.Echo VarType(Oct(8)) & " " & Oct(0) & " " & Oct(8) & " " & Oct(255) & " " & Oct(-1) & " " & Oct(CLng(-1)) & " " & Oct(Empty) & " " & IsNull(Oct(Null))
Dim src, r1, r2, r3, r4
src = Array("Alpha", "beta", "ALPHABET", "gamma")
r1 = Filter(src, "alp", True, 1)
r2 = Filter(src, "Alp", True, 0)
r3 = Filter(src, "alp", False, 1)
r4 = Filter(src, "zzz")
WScript.Echo Join(r1, ",") & "|" & Join(r2, ",") & "|" & Join(r3, ",") & "|" & LBound(r4) & ":" & UBound(r4)
