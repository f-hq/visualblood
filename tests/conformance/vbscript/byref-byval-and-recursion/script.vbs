Option Explicit
Sub Bump(ByRef n, ByVal d)
    n = n + d
    d = 999
End Sub
Function Fact(ByVal n)
    If n <= 1 Then
        Fact = 1
        Exit Function
    End If
    Fact = n * Fact(n - 1)
End Function
Dim a, b
a = 10
b = 5
Bump a, b
WScript.Echo a & "|" & b
Bump (a), b
WScript.Echo a
Call Bump(a, 2)
WScript.Echo a & "|" & Fact(6)
