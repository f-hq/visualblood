Option Explicit
Dim a(1, 2)
a(0, 0) = 1: a(0, 1) = 2: a(0, 2) = 3
a(1, 0) = 4: a(1, 1) = 5: a(1, 2) = 6
Dim v, s
s = ""
For Each v In a
    If Len(s) > 0 Then s = s & ","
    s = s & CStr(v)
Next
WScript.Echo LBound(a, 1) & ":" & UBound(a, 1) & "x" & LBound(a, 2) & ":" & UBound(a, 2) & "|" & s
Dim s2
s2 = ""
For Each v In Array("p", "q", "r", "s")
    If v = "r" Then Exit For
    s2 = s2 & v
Next
WScript.Echo s2
