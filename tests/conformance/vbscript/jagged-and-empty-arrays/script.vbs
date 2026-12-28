Option Explicit
Dim e, j
e = Array()
j = Array(Array(1, 2), Array("a", "b", "c"))
WScript.Echo LBound(e) & ".." & UBound(e)
WScript.Echo UBound(j) & "|" & j(0)(1) & "|" & j(1)(2) & "|" & UBound(j(1))
