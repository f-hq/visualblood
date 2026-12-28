Option Explicit
Sub Bump(ByRef x, ByVal y)
    x = x + 10
    y = y + 10
End Sub
Dim arr(2), total, item
arr(0) = 1: arr(1) = 2: arr(2) = 3
total = 0
For Each item In arr
    total = total + item
Next
Dim emptyArr, cnt
emptyArr = Split("")
cnt = 0
For Each item In emptyArr
    cnt = cnt + 1
Next
Dim a, b
a = 5: b = 5
Bump a, b
Bump arr(1), arr(2)
WScript.Echo total & "|" & cnt & "|" & a & "," & b & "|" & arr(1) & "," & arr(2)
