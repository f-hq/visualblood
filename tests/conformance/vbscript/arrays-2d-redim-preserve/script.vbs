Option Explicit
Dim a()
ReDim a(1, 2)
a(0, 0) = 1 : a(1, 2) = 7
ReDim Preserve a(1, 4)
WScript.Echo LBound(a, 1) & ":" & UBound(a, 1) & "|" & LBound(a, 2) & ":" & UBound(a, 2)
WScript.Echo a(0, 0) & "," & a(1, 2) & "," & IsEmpty(a(1, 4))
Erase a
WScript.Echo IsArray(a)
