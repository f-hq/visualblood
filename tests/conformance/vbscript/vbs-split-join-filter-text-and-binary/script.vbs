Option Explicit
Function Desc(a)
    Dim lb, ub
    lb = LBound(a): ub = UBound(a)
    If ub < lb Then Desc = lb & ".." & ub Else Desc = lb & ".." & ub & ":" & Join(a, "/")
End Function
WScript.Echo Desc(Split("")) & "|" & Desc(Split("a,b,c", ",", 0)) & "|" & Desc(Split("a,b,c", ",", 2)) & "|" & Desc(Split("aAb", "a", -1, vbTextCompare))
WScript.Echo Desc(Filter(Array("a", "Ab", "c", "BA"), "a", True, vbBinaryCompare)) & "|" & Desc(Filter(Array("a", "Ab", "c", "BA"), "a", True, vbTextCompare)) & "|" & Desc(Filter(Array("a", "b"), "a", False))
WScript.Echo Join(Array("x", Empty, "y"), "-")
