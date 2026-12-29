Option Explicit
Dim a(1, 2), i, j, x, s
For i = 0 To 1
    For j = 0 To 2
        a(i, j) = i * 10 + j
    Next
Next
s = ""
For Each x In a
    s = s & x & ","
Next
Dim e, cnt
cnt = 0
For Each e In Array()
    cnt = cnt + 1
Next
Dim v, stopAt
stopAt = ""
For Each v In Array("a", "b", "c", "d")
    If v = "c" Then Exit For
    stopAt = stopAt & v
Next
WScript.Echo s & "|" & cnt & "|" & stopAt
