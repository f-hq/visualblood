Option Explicit
Dim i, s1, s2, s3
s1 = ""
For i = 7 To 1 Step -2
    If i = 3 Then Exit For
    If Len(s1) > 0 Then s1 = s1 & ","
    s1 = s1 & i
Next
i = 0: s2 = ""
Do While i < 3
    i = i + 1
    s2 = s2 & i
Loop
i = 0: s3 = ""
Do
    i = i + 1
    s3 = s3 & i
Loop Until i >= 3
Dim w, s4
w = 3: s4 = ""
While w > 0
    s4 = s4 & w
    w = w - 1
Wend
WScript.Echo s1 & "|" & s2 & "|" & s3 & "|" & s4
