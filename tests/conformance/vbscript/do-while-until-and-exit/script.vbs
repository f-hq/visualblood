Option Explicit
Dim i, s
i = 0 : s = ""
Do While i < 4
    i = i + 1
    If i = 3 Then Exit Do
    s = s & i
Loop
WScript.Echo s
i = 0 : s = ""
Do
    i = i + 1
    s = s & i
Loop Until i >= 3
WScript.Echo s
Dim w, sum
w = 1 : sum = 0
While w <= 5
    sum = sum + w
    w = w + 1
Wend
WScript.Echo sum
Dim item, total
total = 0
For Each item In Array(2, 4, 6, 8)
    If item = 6 Then Exit For
    total = total + item
Next
WScript.Echo total
