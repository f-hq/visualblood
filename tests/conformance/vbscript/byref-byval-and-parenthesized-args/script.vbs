Option Explicit
Sub Bump(ByRef x)
    x = x + 10
End Sub
Sub Keep(ByVal x)
    x = x + 10
End Sub
Dim a, b, c, arr(1)
a = 5: b = 5: c = 5: arr(0) = 1: arr(1) = 2
Bump a
Bump (b)
Keep c
Call Bump(arr(1))
WScript.Echo a & "," & b & "," & c & "|" & arr(0) & "," & arr(1)
