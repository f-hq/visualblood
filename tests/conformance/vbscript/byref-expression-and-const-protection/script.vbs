Option Explicit
Const K = 7
Sub Bump(ByRef v)
    v = v + 100
End Sub
Dim x, arr(1)
x = 5
arr(1) = 9
Bump (x)
Bump x + 0
Bump 5
Bump K
WScript.Echo x & "," & K
Bump x
Bump arr(1)
WScript.Echo x & "," & arr(1)
