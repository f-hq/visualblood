Option Explicit
Dim e, a, b, m(2, 3)
e = Array()
a = Array(Array(10, 20), Array(30, 40))
b = a
b(0)(1) = 99
WScript.Echo UBound(e) & "|" & LBound(m, 1) & ".." & UBound(m, 1) & "," & LBound(m, 2) & ".." & UBound(m, 2)
WScript.Echo a(0)(1) & "," & b(0)(1) & "," & a(1)(0)
