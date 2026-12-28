Option Explicit
Sub Mut(ByRef a, ByVal b)
    a = a + 10
    b = b + 10
End Sub
Dim x, y, z
x = 1: y = 2: z = 3
Mut x, y
Mut (z), y
WScript.Echo x & "|" & y & "|" & z
