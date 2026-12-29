Option Explicit
Dim n, s1, s2, s3, s4, s5
n = 0
Do While n < 3
    s1 = s1 & n: n = n + 1
Loop
n = 0
Do Until n = 3
    s2 = s2 & n: n = n + 1
Loop
n = 5
Do
    s3 = s3 & n: n = n + 1
Loop While n < 5
n = 0
Do
    If n = 2 Then Exit Do
    s4 = s4 & n: n = n + 1
Loop Until n = 10
n = 0
While n < 3
    s5 = s5 & n: n = n + 1
Wend
WScript.Echo s1 & "|" & s2 & "|" & s3 & "|" & s4 & "|" & s5
