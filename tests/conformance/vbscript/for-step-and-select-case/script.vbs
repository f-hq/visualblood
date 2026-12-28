Option Explicit
Dim i, lim, st, s1, s2, j, res
lim = 6 : st = 2 : s1 = ""
For i = 1 To lim Step st
    s1 = s1 & i & ","
    lim = 50
    st = 1
Next
WScript.Echo s1 & "end=" & i

s2 = ""
For j = 5 To 1 Step -2
    s2 = s2 & j & ","
Next
WScript.Echo s2 & "end=" & j

Dim x
For Each x In Array(1, 3, 5, 9)
    Select Case x
        Case 1, 2
            res = "low"
        Case 3, 5
            res = "mid"
        Case Else
            res = "other"
    End Select
    WScript.Echo x & ":" & res
Next
