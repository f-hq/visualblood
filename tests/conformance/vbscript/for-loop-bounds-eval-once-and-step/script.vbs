Option Explicit
Dim i, lim, stp, s
lim = 3: stp = 1: s = ""
For i = 1 To lim Step stp
    lim = 100
    stp = 10
    s = s & i & ","
Next
WScript.Echo s & "end=" & i
Dim j, k
k = 0
For j = 5 To 2 Step 1
    k = k + 1
Next
WScript.Echo "zero=" & k & ",j=" & j
Dim m, t
t = ""
For m = 6 To 0 Step -2
    t = t & m & ","
Next
WScript.Echo t & "end=" & m
