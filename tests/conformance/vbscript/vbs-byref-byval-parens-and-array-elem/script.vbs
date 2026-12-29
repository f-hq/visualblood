Option Explicit
Sub Mut(ByRef a, ByVal b)
    a = a + 10
    b = b + 100
End Sub

Class Box
    Public X
End Class

Dim v1, v2, v3, arr(2), bx
v1 = 1: v2 = 2: v3 = 3
Mut v1, v2
Mut (v3), v2
arr(1) = 5
Mut arr(1), v2
Set bx = New Box: bx.X = 7
Mut bx.X, v2
WScript.Echo v1 & "|" & v2 & "|" & v3 & "|" & arr(1) & "|" & bx.X
