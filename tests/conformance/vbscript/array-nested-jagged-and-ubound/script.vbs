Option Explicit
Dim a
a = Array(Array(10, 20), Array(30, 40, 50))
WScript.Echo LBound(a) & ".." & UBound(a) & "|" & a(0)(1) & "|" & a(1)(2) & "|" & UBound(a(1))
ReDim Preserve a(2)
a(2) = Array(60, 70)
WScript.Echo UBound(a) & "|" & a(2)(0) & "," & a(2)(1)
