Option Explicit
Dim i, s1, s2, s3
i = 0: s1 = ""
Do While i < 5
    i = i + 1
    If i = 4 Then Exit Do
    s1 = s1 & i
Loop
i = 0: s2 = ""
Do
    i = i + 1
    s2 = s2 & i
Loop Until i >= 3
i = 3: s3 = ""
While i > 0
    s3 = s3 & i
    i = i - 1
Wend
WScript.Echo s1 & "|" & s2 & "|" & s3
