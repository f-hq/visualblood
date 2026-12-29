Option Explicit
Dim a(2, 3, 1)
a(1, 2, 1) = 77
WScript.Echo LBound(a, 1) & ".." & UBound(a, 1) & "|" & LBound(a, 2) & ".." & UBound(a, 2) & "|" & LBound(a, 3) & ".." & UBound(a, 3) & "|" & a(1, 2, 1)
Dim d()
ReDim d(1, 1)
d(0, 0) = "x": d(1, 1) = "y"
ReDim Preserve d(1, 2)
d(1, 2) = "z"
WScript.Echo d(0, 0) & "|" & d(1, 1) & "|" & d(1, 2) & "|" & UBound(d, 2)
Erase a
WScript.Echo IsEmpty(a(1, 2, 1))
