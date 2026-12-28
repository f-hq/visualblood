Option Explicit
Sub Bump(ByRef v)
    v = v + 10
End Sub
Sub NoBump(ByVal v)
    v = v + 10
End Sub
Dim x, a(2)
x = 5
Bump x
WScript.Echo "x1=" & x
Bump (x)
WScript.Echo "x2=" & x
NoBump x
WScript.Echo "x3=" & x
Call Bump(x)
WScript.Echo "x4=" & x
a(1) = 7
Bump a(1)
WScript.Echo "a1=" & a(1)
